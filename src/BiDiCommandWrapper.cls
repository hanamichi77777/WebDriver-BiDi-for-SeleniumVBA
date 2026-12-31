VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BiDiCommandWrapper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
' WebDriver BiDi for SeleniumVBA
' https://github.com/hanamichi77777/WebDriver-BiDi-for-SeleniumVBA
' MIT License / Copyright (c) hanamichi77777
Private Const BIDI_WRAPPER_VERSION As String = "8.9"
'
' BiDiCommandWrapper owns command policy, recovery and SPA synchronization;
' BiDiSocketCommunicator owns transport and request IDs.
'
' Main funnels:
'   Result JS: CallScript -> WrapInSafetyShell -> ExecuteBiDiCommand.
'   DOM action: ExecuteBaseAction -> Prepare -> Execute -> Sync.
'   SPA wait: MasterWaitEngine -> EvaluateWaitCondition -> EvaluateSpaIdleCondition.
'
' Preserve these invariants:
'   - JSON field access follows the three-category policy above TryGetObjectField.
'   - Abandoned capture cleanup may still touch shared signal/diagnostic state from a newer generation; keep such cleanup generation-aware when extending it.
'   - m_waitStackDepth tracks nested active wait loops.
'   - SendAndReceive pumps Office messages only when AllowUiPump is explicitly enabled (default False).
'   - Ambiguous outcomes are never replayed when they may duplicate state or overlap.
'   - ERR_CONSENSUS_HALT propagates; ordinary post-action sync failure is best-effort.
'   - Completion arms are one-shot and consumed by the next SPA-idle wait.
'   - File-dialog composite actions preserve completion arms until input.setFiles completes.
'   - Polling retries only classified transient protocol errors; fatal errors surface immediately.
'   - PostScript id 2 is reserved, send-only, and its response is discarded.
'
' OERN is limited to captured or deliberately best-effort scopes; it must not hide
' the primary action result or structural response errors.
Private socket_ As BiDiSocketCommunicator
' socket_.ConnectionGeneration captured by ConnectTo; 0 = no bound session (guard inactive).
' A different value means the transport was silently reconnected and the subscriptions made
' by ConnectTo no longer deliver events on it.
Private m_boundConnectionGeneration As Long
' True when no live session still requires teardown.
Private m_shutdownCompleted As Boolean
Private m_useTrustedClick As Boolean        ' default False -> synthetic JS clicks (proven path); True = trusted pointer clicks (opt-in)
Private m_useNativeKeys As Boolean          ' default False -> key-event input; True = native key input when ExecuteInputValue omits useNativeKeys
Private m_noVisibleMatchPreference As Boolean ' default False -> interactive XPath actions prefer the first visible match
Private m_debugMode As Boolean              ' Backing field for the DebugMode property. Default On; set in Class_Initialize.

' Session-scoped preload registration; it is not retroactive for existing closed roots.
' The generation guard also lets a later inert preload contain an addPreloadScript whose
' response was lost, so an orphaned unlocker cannot affect future realms indefinitely.
Private m_shadowUnlockerRegistered As Boolean
Private m_shadowUnlockerScriptId As String
Private m_shadowUnlockerSuppressorScriptId As String
Private m_shadowUnlockerContainmentRisk As Boolean
Private m_lastShadowUnlockerGuardGeneration As Double

' AutoClicker preload scripts are session-scoped browser state. Track them by canonical locator key so
' duplicate XPath registrations cannot create multiple observers/clicks in future realms.
Private m_autoClickerScriptIds As Dictionary
Private m_autoClickerTimeouts As Dictionary
' A7: every AutoClicker preload participates in a per-realm generation guard keyed by locator.
' A later generation supersedes older/unknown duplicate preload scripts without allowing duplicate clicks.
Private m_autoClickerGenerations As Dictionary
' A suppressor is an inert higher-generation preload intentionally left session-scoped after unregister.
' It prevents an older script whose addPreloadScript response was lost from becoming active again.
Private m_autoClickerSuppressorScriptIds As Dictionary
' XPath entries here mean an ambiguous registration could not yet be proven contained.
Private m_autoClickerContainmentRisks As Dictionary
Private m_lastAutoClickerGuardGeneration As Double

' Last post-action sync; Attempted=False means no sync was requested.
Private m_lastSyncAttempted As Boolean
Private m_lastSyncSucceeded As Boolean
Private m_lastSyncErrorNumber As Long
Private m_lastSyncErrorSource As String
Private m_lastSyncErrorDescription As String

Private m_isRecovering As Boolean
Private m_lastTelemetryTick As Currency
Private Const MAX_CONTEXT_RECOVERY_RETRIES As Long = 5
Private m_consecutiveCdpFailures As Long
Private Const MAX_CONSECUTIVE_CDP_FAILURES As Long = 5

Private m_navigationDetected As Boolean   ' Flag: navigationStarted event received
Private m_navigationContextId As String   ' Context ID where navigation was detected

' A6: one navigation transaction may correlate its browsingContext.navigate result with the
' main-document network.responseStarted event carrying the same BiDi navigation id. This is
' the only source used for HTTP status; browsingContext.navigate itself has no HTTP status.
Private m_navHttpCaptureInProgress As Boolean
Private m_navHttpCaptureArmed As Boolean
Private m_navHttpCaptureOwnerContextId As String
Private m_navHttpCaptureExpectedNavigationId As String
Private m_navHttpCaptureExpectedUrl As String
Private m_navHttpCaptureStatusKnown As Boolean
Private m_navHttpCaptureStatus As Long
Private m_navHttpCaptureStatusText As String
Private m_navHttpCaptureResponseUrl As String
Private m_navHttpCaptureRedirectCount As Long
Private m_navHttpCaptureLossBaseline As Long

' N7: per-attempt observation boundary for a navigate command that Chromium reports as
' superseded by another navigation. This state never authorizes a retry of the original URL;
' it only proves that a later navigationStarted event occurred in the same target context.
Private m_navSupersessionWatchArmed As Boolean
Private m_navSupersessionOwnerContextId As String
Private m_navSupersessionObservedCount As Long
Private m_navSupersessionNavigationId As String
Private m_navSupersessionUrl As String

Private m_waitStackDepth As Long ' Tracks recursion depth of active wait loops
' Absolute nowMs deadline for commands issued inside a MasterWaitEngine segment; 0 = unbounded.
' INVARIANT: never left set across WaitHeartbeat, where Office callbacks may run.
Private m_commandDeadlineMs As Double

Private m_lastHudKey As String        ' Fingerprint of last HUD payload (msg+color)
Private m_lastHudCtx As String        ' Context the last HUD was rendered into
Private m_lastHudRetryTick As Currency ' Throttle timestamp for HUD send retries

Private m_mainContextId As String
Private m_lostMainContextId As String
Private m_mainContextState As MainContextState
Private m_contextLifecycleDroppedEventsBaseline As Long
Private m_contextLifecycleNeedsReconcile As Boolean
Private m_cdpSessionId As String
Private m_cachedRealmIds As Dictionary ' Cached Execution Realm ID
Private m_validatedContexts As Dictionary ' Context IDs confirmed present in the tree (skips repeat getTree)
Private m_contextRoutes As Dictionary ' ctx -> "context" | "realm" (see IsRealmRoutedContext)
Private m_contextRouteEvaluating As Boolean
Private m_activeSubscriptions As Dictionary ' Event Management (Aggregation)
' Context destruction removes event/context keys from the active delta registry, but the server-
' issued subscription ID remains ours until session.unsubscribe confirms release.
Private m_retiredSubscriptionIds As Dictionary
' If transport teardown prevents a confirmed session.unsubscribe, retain the issued IDs plus
' the BiDi session identity. A same-session reconnect must discharge them before subscribing again.
Private m_pendingSubscriptionCleanupIds As Dictionary
Private m_pendingSubscriptionCleanupSessionIdentity As String
Private m_currentSessionIdentity As String
Private m_isProcessingQueue As Boolean

' Events can be successfully received and parsed, then fail inside DispatchGlobalEvents.
' Such messages are already consumed from the FIFO, so track them as upper-layer event loss.
Private m_dispatchEventLossCount As Long
Private m_dispatchLifecycleEventLossCount As Long
Private m_dispatchDownloadEventLossCount As Long
Private m_dispatchFileDialogEventLossCount As Long
Private m_dispatchUnknownCriticalEventLossCount As Long

' Chromium BiDi may leave fetchError.errorText empty for blocked requests;
' classify [BLOCK] by matching the URL against the installed block patterns.
Private m_blockingPatterns As Collection

Private Const DEFAULT_IDLE_STABLE_MS As Long = 500
Private Const DEFAULT_IDLE_TIMEOUT_MS As Long = 10000
Private Const DEFAULT_COMMAND_TIMEOUT_MS As Long = 30000
Private Const NAVIGATION_INTERACTIVE_TRANSPORT_FLOOR_MS As Long = 60000
Private Const COMMAND_CORRELATION_TIMEOUT_MARGIN_MS As Long = 5000
Private Const DEFAULT_STALE_RETRIES As Long = 3
Private Const SHORT_WAIT_MS As Long = 500
' Trusted click: a target that exists before layout (zero-size box) is re-tested for the action's
' maxTimeoutMs before the node-addressed synthetic fallback is used; this value applies only when
' no positive action timeout is available.
Private Const TRUSTED_ZERO_BOX_WAIT_MS As Long = 10000
Private Const TRUSTED_ZERO_BOX_POLL_MS As Long = 100

' Internal non-blocking drains are fairness slices, not full FIFO flushes. Remaining events
' stay queued for later passes; no event is discarded by these limits.
' URL-stability heartbeat skips only the 32-message fairness cap; it retains the 250ms
' budget and ProcessRecorderQueueCore's shared 1000-message safety cap.
Private Const NONBLOCKING_DRAIN_MAX_MESSAGES As Long = 32
Private Const NONBLOCKING_DRAIN_BUDGET_MS As Long = 250

' Discovery Log ring-buffer limit.
Private Const MAX_LOG_SIZE As Long = 5000
' Optional Discovery response-body capture. The collector-side limit is a per-item eligibility
' threshold (NOT truncation); the logged-character limit is a separate AI/token-size guard.
Private Const DEFAULT_MAX_COLLECTED_BODY_SIZE As Long = 262144   ' 256 KiB encoded-size eligibility
Private Const DEFAULT_MAX_LOGGED_BODY_CHARS As Long = 8192       ' 8 Ki characters written per body after AI compaction
Private Const MAX_BODY_CAPTURE_COUNT As Long = 25
Private Const MAX_BODY_PER_KEY As Long = 1
Private Const MAX_BODY_CANDIDATE_INDEX As Long = 1000     ' metadata-only candidates per data type; bodies chosen at Stop
Private Const BODY_PRE_WAIT_WINDOW_SEC As Double = 1.5   ' arrivals this close before a SPA wait count as wait-related
Private Const BODY_SELECTION_DESC As String = "evidence>pattern>wait>other,newest-first"
Private Const RAW_HEADER_ABSENT As Long = 0
Private Const RAW_HEADER_FOUND As Long = 1
Private Const RAW_HEADER_UNCERTAIN As Long = 2
Private Const BODY_GETDATA_TIMEOUT_MS As Long = 5000

' AI-oriented JSON body compaction. Keep structural evidence while avoiding token-heavy payloads.
' Parseable XSSI/length-framed envelopes and JSON strings nested inside JSON are normalized first.
' Normal pass preserves a useful sample; strict pass is retried only when the result still exceeds
' DEFAULT_MAX_LOGGED_BODY_CHARS. Any remaining excess is finally truncated by the existing guard.
Private Const BODY_AI_MAX_STRING_CHARS As Long = 256
Private Const BODY_AI_MAX_ARRAY_ITEMS As Long = 3
Private Const BODY_AI_MAX_OBJECT_MEMBERS As Long = 24
Private Const BODY_AI_STRICT_MAX_STRING_CHARS As Long = 128
Private Const BODY_AI_STRICT_MAX_ARRAY_ITEMS As Long = 2
Private Const BODY_AI_STRICT_MAX_OBJECT_MEMBERS As Long = 10
Private Const BODY_AI_MAX_RECURSION_DEPTH As Long = 16
Private Const BODY_AI_LOSSLESS_SOURCE_MAX_CHARS As Long = 4096   ' half of log cap: normalize small framed JSON without lossy sampling
' Manual Discovery DOM sampling uses the existing SPA probe. Keep the normal cadence aligned
' with the probe/recorder's ~100ms granularity, but back off after a failed probe recovery so
' navigation/realm churn cannot become a tight script.evaluate retry loop.
Private Const DISCOVERY_DOM_POLL_MS As Long = 100
Private Const DISCOVERY_PROBE_RETRY_MS As Long = 500
' v7.6: a script call sent to a top-level context whose navigation has started is held by the
' browser until the new document commits (seen as a 5-22 s recorder stall ending in Context Lost).
' Manual DOM sampling therefore pauses from navigationStarted until the new document appears.
' The cap equals the transport floor, so a pause never costs more than the hung call it replaces.
Private Const DISCOVERY_NAV_POLL_PAUSE_MAX_MS As Long = 30000
' v7.6: the manual poll's probe query is bounded and never enters context recovery. The pause
' above cannot cover a query sent just before navigationStarted reaches VBA (seen on Edge on
' every link click), so this bound is what limits such a stall. Same bound as the v7.4
' maintenance calls.
Private Const DISCOVERY_POLL_COMMAND_TIMEOUT_MS As Long = 2000
' Bounded critical-incident ring independent of Discovery Log recording.
Private Const MAX_FORENSIC_INCIDENT_LOG_SIZE As Long = 512
Private Const MAX_FORENSIC_INCIDENT_LINE_CHARS As Long = 2048
Private Const MAX_SUPPRESSED_KEYS As Long = 2000
Private Const MAX_SUPPRESSED_SUMMARY_LINES As Long = 25
Private Const MAX_CONSOLE_LOG_TEXT_SIZE As Long = 2000
Private Const MIN_MSG_SIZE As Long = 10     ' Ignore extremely short messages
' Reserved send-only ID; communicator discards its response.
Private Const POST_SCRIPT_ID As Long = 2

Private Const DEFAULT_IGNORE_SELECTORS As String = "script, link, input[type='hidden'], .vba-ignore, #vba-bidi-hud, [id^='sizzle']"
Private Const DEFAULT_IGNORE_NETWORK As String = "google-analytics, doubleclick, /collect, /beacon, .woff2, favicon.ico"
' v15: listeners are restored inside the page as soon as document.open/write replaces the document;
' pointerdown/click on a SELECT also log its selected text (re-picking the current value fires no change).
Private Const USER_ACTION_SCRIPT_VERSION As Long = 16 ' v16: class values kept as whole names (max 96 chars) on target/actionable/dialog/shadowHost/ancestors, dropped again when the line would exceed its cap; v14: captureFrameDomActivity (default True, needs captureUserActions) pushes coalesced DOM mutations from iframe documents as [SPA-ACT-FRAME], following Shadow Roots (Unlocker hook); v13: treeitem, switch, slider and other ARIA widget roles count as actionable; observer exposes getSeq for the end-of-recording sequence check; v12: sibling=k/n for id-less elements with same-tag siblings; non-breaking spaces in text= kept as \u00a0; v11: select change inside Shadow DOM and label activation no longer add duplicate click lines, and a click on an icon/span inside a button or link no longer adds a focusin line; v10: rehook(keep) keeps pointer pairing for popup ensure; v9: non-rendered text excluded, actionable=(none)
Private Const SPA_PROBE_VERSION As Long = 49 ' Internal probe generation/quiet/filter/health-diagnostic/observation-start/overflow contract
Private m_userIgnoreSelectors As Collection
Private m_userIgnoreNetworkPatterns As Collection
Private m_idleFilterRevision As Long          ' increments whenever VBA-side ignore filters change
Private m_probeFilterRevisions As Dictionary ' context ID -> last filter revision pushed into that probe
Private m_probeKnownReadyContexts As Dictionary ' context ID -> True after this document has had a verified healthy probe
Private m_reportedInvalidSelectors As Dictionary ' selector -> one-shot diagnostic emitted this session

Private m_recorderLogs As Collection
Private m_isRecording As Boolean
Private m_recorderStartTime As Double

' Recorder queue diagnostics ([RECORDER-QUEUE-STATS]); counters only, never influence dispatch.
Private m_rqEvents As Long
Private m_rqParsed As Long
Private m_rqFast As Long
Private m_rqFastMs As Double
Private m_rqDrains As Long
Private m_rqParseMs As Double
Private m_rqMaxLagMs As Double
Private m_rqMaxLagArrivalSec As Double
Private m_rqLagOver1s As Long
Private m_rqLagOver5s As Long
Private m_rqMaxDepth As Long
Private m_rqMaxDrainGapMs As Double
Private m_rqMaxDrainGapEndSec As Double
Private m_rqLastDrainEndMs As Double
Private m_rqLossBaseline As Long
Private m_rqOversizeBaseline As Long
Private m_rqFifoOverflowBaseline As Long
' [FIFO-PHASE] diagnostics: communicator FIFO-overflow count at the previous phase mark, and
' whether the navigate path has already marked the start of the following settle.
Private m_fifoPhaseLastOverflow As Long
Private m_fifoPhaseSettleMarked As Boolean
' Drain-level overflow marks ([FIFO-PHASE] phase=manual-drain/drain) use their own baseline so
' the navigate/settle marks keep their deltas; lines are capped per recording.
Private m_fifoDrainLastOverflow As Long
Private m_fifoDrainLinesWritten As Long
Private m_fifoDrainLinesOmitted As Long
' While recording, the communicator FIFO count cap is raised so bursts wait instead of being
' evicted; the previous cap is restored when recording ends. 0 = not raised.
Private Const RECORDER_FIFO_COUNT_CAP As Long = 20000
Private Const RECORDER_FIFO_BYTE_CAP As Long = 134217728 ' 128 MiB of LenB while recording
Private m_recorderFifoCapPrev As Long
Private m_recorderFifoCapRaised As Boolean
Private m_recorderFifoCapText As String
Private m_recorderFifoBytesPrev As Long
Private m_recorderFifoBytesRaised As Boolean
Private m_recorderFifoBytesText As String
Private m_rqFifoByBytesBaseline As Long
Private m_rqParsedOversizeBaseline As Long
Private m_rqMalformedBaseline As Long
Private m_rqDispatchBaseline As Long
Private m_rqCriticalBaseline As Long
Private m_rqLossCauseShown As Boolean   ' asyncLossSinceStart cause list written (LEGEND gating)
Private m_rqReduced As Long             ' events parsed from a reduced copy
Private m_rqReducedFallback As Long     ' reduced copy failed to parse; original parsed instead (expected 0)
Private m_excludeResources As Boolean
Private m_excludeScripts As Boolean
Private m_discoveryDomCaptureEnabled As Boolean ' manual Discovery: poll SPA probe into [SPA-ACT]
Private m_discoveryManualPumpActive As Boolean  ' True only inside RecordEventsForSeconds
Private m_discoveryDomContextId As String       ' current top-level context used by manual DOM sampling
Private m_nextDiscoveryDomPollMs As Double      ' nowMs deadline; 0 = sample on next recorder pump
Private m_discoveryNavPauseCtx As String        ' top-level context whose navigation pauses DOM sampling ("" = none)
Private m_discoveryNavPauseSinceMs As Double    ' nowMs when that pause began
Private m_discoveryNavPauseDocUrl As String     ' last DCL URL of the sampled top context (fragment check)
Private m_discoveryNavPauseCount As Long        ' [RECORDER-QUEUE-STATS] navPollPauses
Private m_discoveryNavPauseTimeouts As Long     ' [RECORDER-QUEUE-STATS] navPauseTimeouts
Private m_discoveryPollQueryFailures As Long    ' [RECORDER-QUEUE-STATS] pollQueryFailures
Private m_discoveryPromptOpenCtxs As Dictionary ' contexts with an open JS dialog (DOM sampling paused)
Private m_discoveryPromptPauseCount As Long     ' [RECORDER-QUEUE-STATS] promptPollPauses
' Opt-in, event-driven manual interaction evidence; no input text is captured.
Private m_captureUserActions As Boolean
Private m_actionSessionToken As String
Private Const USER_ACTION_PUSH_PREFIX As String = "__SVBA_USER_ACTION__"
' Stop notification from a dedicated about:blank tab; never from the recorded page.
Private Const DISCOVERY_STOP_PUSH_PREFIX As String = "__SVBA_DISCOVERY_TAB_STOP__"
Private m_discoveryStopTabContextId As String
Private m_discoveryStopTabToken As String
Private m_discoveryStopRequested As Boolean
Private m_discoveryStopTabDestroyed As Boolean
Private m_discoveryStopTabUsed As Boolean
Private m_userActionPreloadScriptId As String
' Per-context document load diagnostics and deferred reattachment for document.open/write.
' A repeated DOMContentLoaded in the SAME ready realm may erase document listeners.
Private m_userActionReadyRealmByContext As Dictionary
Private m_userActionSeenPushKeys As Dictionary   ' ctx|realm|kind|seq already logged (pushes can be re-delivered)
Private m_userActionReplayDropped As Long
' v13 per-realm sequence checks (recorder-run scoped; see FinalizeUserActionSeqChecks).
Private m_userActionSeqReceived As Dictionary     ' realm -> Dictionary(CStr(seq) -> True) of logged numbered pushes
Private m_userActionSeqMax As Dictionary          ' realm -> highest logged seq
Private m_userActionSeqCtx As Dictionary          ' realm -> ctx of the latest logged push
Private m_userActionSeqDropped As Dictionary      ' realm|seq -> True: discarded by popup scope handling
Private m_userActionConfirmSeqs As Dictionary     ' realm|seq -> True: click-confirm received
Private m_userActionFinalSeq As Dictionary        ' realm -> last issued seq read at dispose
Private m_userActionFinalCtx As Dictionary        ' realm -> ctx that answered the dispose
Private m_userActionGapNumbers As Long
Private m_userActionScopeDroppedNumbers As Long
Private m_userActionConfirmOrphans As Long
Private m_userActionSeqEndChecked As Long
Private m_userActionSeqEndUnverified As Long
Private m_userActionCtxUrlByRealm As Dictionary  ' realm -> ctxUrl, restored when Back brings a cached page back
Private m_userActionLastDclRealmByContext As Dictionary
' Per-context last observed document-load URL, pinned across same-realm DOM rewrites.
' Not the page JS document.URL; do not use as an exact frame selector without verification.
Private m_userActionContextUrlByContext As Dictionary
Private m_userActionPendingRebind As Dictionary
Private m_userActionRebindCount As Long
Private m_userActionRebindErrors As Long
Private m_userActionRebindGone As Long
Private m_userActionCount As Long
Private m_userActionConfirmCount As Long
Private m_userActionInstallCount As Long
Private m_userActionTopReadyCount As Long
Private m_userActionMissingRealm As Long
Private m_userActionParseErrors As Long
Private m_captureFrameDom As Boolean           ' StartDiscoveryLog captureFrameDomActivity (default True; effective only with captureUserActions, like capturePopupActions)
Private m_frameDomPushCount As Long            ' [SPA-ACT-FRAME] lines logged
Private m_frameDomUnscopedDropped As Long      ' frame DOM pushes discarded before their context scope was resolved
Private m_userActionCleanupWarnings As Long
' Popup/new-tab action capture (StartDiscoveryLog capturePopupActions, default True; needs captureUserActions).
' The observer preload is registered for ALL contexts; scope is enforced on receipt:
' recorder top + descendant frames + top-level contexts whose originalOpener is in scope.
Private m_capturePopupActions As Boolean
Private m_popupScopeAllowed As Dictionary      ' ctx -> True (in scope)
Private m_popupScopeRejected As Dictionary     ' ctx -> True (decided out of scope)
Private m_userActionSeenContexts As Dictionary ' ctx -> True (sent a token push; dispose target)
Private m_popupPending As Collection           ' Array(ctx, json, message, relTime, arrival, receivedMs)
Private m_popupScopeOpenedCount As Long
Private m_popupDeferredCount As Long
Private m_popupDeferredAcceptedCount As Long
Private m_popupOutOfScopeDropped As Long
Private m_popupUnresolvedDropped As Long
Private m_popupPendingOverflow As Long
Private Const POPUP_PENDING_MAX As Long = 200
Private Const POPUP_PENDING_RESOLVE_MS As Double = 300#
Private Const POPUP_PENDING_GIVEUP_MS As Double = 3000#
Private m_popupNextResolveMs As Double
Private m_popupOpenedContexts As Dictionary    ' top-level contexts added via originalOpener
Private m_popupEnsureDue As Dictionary         ' ctx -> nowMs when the observer check is due
Private m_userActionInstallJs As String        ' observer function (popup mode only)
Private Const POPUP_ENSURE_DELAY_MS As Double = 100#
' During Discovery recording, GLOBAL network.responseCompleted stays subscribed through
' navigation URL-stability. Existing global subscriptions are reused; otherwise one is created.
' Cleanup is handled by the wrapper-wide active-subscription registry.
' Request-hop diagnostics remain useful independently of recorder pause handling.
Private m_recRequestHops As Dictionary              ' (request id, redirectCount) -> hop diagnostics
Private m_discoveryStartInProgress As Boolean
' beforeRequestSent is recorder-only; no latency pairing is retained.
Private m_recSuppByKey As Dictionary       ' normalized key -> suppressed-event count
Private m_recRequestUrlById As Dictionary   ' full request id -> latest raw URL, including suppressed requests
Private m_recRequestKeyById As Dictionary   ' full request id -> latest normalized key, including suppressed requests
Private m_recSuppOverflowCount As Long      ' suppressed events not keyed after the key cap
Private m_droppedHeadCount As Long          ' count of oldest timeline lines evicted by the MAX_LOG_SIZE ring buffer (0 = none)
Private m_recorderTopContextId As String     ' ctx= on network lines is relative to this (empty = unresolved)


' Optional response-body capture is deliberately separate from the 5000-line timeline ring.
' The browser-side collector may retain data even before getData is called, so body capture is
' opt-in and context-scoped. BODY STORE output is written directly to the file stream at Stop.
Private m_bodyCaptureRequested As Boolean
Private m_bodyCaptureActive As Boolean
Private m_bodyCaptureUnavailableReason As String
Private m_bodyCollectorId As String
Private m_bodyCollectorContextId As String
Private m_bodyCollectorCleanupRequired As Boolean
Private m_bodyCandidates As Collection              ' ordered Dictionaries; full request id retained internally
Private m_bodyCandidateCountByKey As Dictionary     ' method + normalized key + MIME -> accepted count
Private m_bodySkipSummary As Dictionary             ' compact skip aggregation; never enters timeline ring
Private m_bodyCandidateSeq As Long                   ' arrival order across response/request candidates
Private m_bodyEvidenceById As Dictionary            ' requestId -> suspect|unresolved (render-evidence verdicts)
Private m_bodyWaitSpans As Collection               ' Array(beginSec, endSec) of recorded SPA waits
Private m_bodyCapturePatterns As Collection         ' user patterns matched against NormalizeEndpointKey output

' Request-body capture is a separate, explicit opt-in. It reuses the same endpoint-pattern list
' but owns a distinct collector because request/response retention and support can differ by browser.
Private m_requestBodyCaptureRequested As Boolean
Private m_requestBodyCaptureActive As Boolean
Private m_requestBodyCaptureUnavailableReason As String
Private m_requestBodyCollectorId As String
Private m_requestBodyCollectorContextId As String
Private m_requestBodyCollectorCleanupRequired As Boolean
Private m_requestBodyCandidates As Collection
Private m_requestBodyCandidateCountByKey As Dictionary
Private m_requestBodySkipSummary As Dictionary

' Critical forensic incidents are retained even when Discovery Log recording is OFF.
' This ring is intentionally low-volume and survives recorder start/stop and ClearState/FatalReset;
' callers may clear it explicitly through ClearForensicIncidentLog.
Private m_forensicIncidentLogs As Collection
Private m_forensicIncidentDroppedHeadCount As Long

' Completion arms gate SPA idle; a hit restarts the full stable window.
Private m_sigDomArmed As Boolean            ' ArmContentSignal active (existing-element rewrite)
Private m_sigDomSeen As Boolean             ' latched: target-subtree mutation observed
Private m_sigDomXPath As String             ' armed target (diagnostics only)
Private m_sigNetArmed As Boolean            ' ArmNetworkSignal active (API response arrival)
Private m_sigNetSeen As Boolean             ' latched: matching responseCompleted observed
Private m_sigNetPattern As String           ' armed URL pattern (UrlMatchesPattern notation)
Private m_sigNetArmMs As Double             ' monotonic socket clock at ARM; rejects queued pre-arm responses
Private m_sigNetExpectedMethod As String    ' optional HTTP method; by default OPTIONS preflight is excluded
Private m_sigNetStaleWarned As Boolean      ' one-shot warning for pre-arm/stampless response
Private m_sigNetMethodWarned As Boolean     ' one-shot warning for excluded request methods
Private m_signalOwnerContextId As String    ' one browsing context owns every active completion arm
Private m_sigVisArmed As Boolean            ' ArmVisibilitySignal active (new-element appearance)
Private m_sigVisSeen As Boolean             ' latched: target became visible
Private m_sigVisXPath As String             ' armed target (diagnostics only)
Private m_sigLostWarned As Boolean          ' one-shot [SPA-SIGNAL-LOST] warning guard
Private m_sigNetContextMissWarned As Boolean ' one-shot foreign/empty-context match diagnostic
Private m_sigNetAllowContextless As Boolean ' opt-in: empty-context (worker) responses may hit; attribution unverified
Private m_lastProbeQuietMs As Double        ' last polled DOM-quiet diagnostic only
Private m_lastProbeSampleMs As Double       ' VBA monotonic time of the last SPA-probe poll
Private m_lastProbeContextId As String      ' context associated with the last SPA-probe poll
Private m_sigNetHitMs As Double             ' VBA monotonic time when the armed network signal matched
Private m_sigNetHitKey As String            ' normalized key for the matched armed network response
Private m_sigNetContentObserved As Boolean  ' first post-hit content render diagnostic already emitted
Private m_sigNetLoEpochMs As Double         ' armed net HIT completion interval (page epoch ms; 0 = unbounded)
Private m_sigNetHiEpochMs As Double

' Short-lived file-input capture. input.fileDialogOpened is subscribed persistently;
' this local arm is one-shot and owned by exactly one browsing context.
Private m_fileDlgArmed As Boolean
Private m_fileDlgSeen As Boolean
Private m_fileDlgOwnerContextId As String
Private m_fileDlgHasElement As Boolean
Private m_fileDlgSharedId As String
Private m_fileDlgMultipleKnown As Boolean
Private m_fileDlgMultiple As Boolean
Private m_fileDlgContextMissWarned As Boolean
Private m_fileDlgDroppedEventsAtArm As Long

' New top-level context capture: baseline snapshot plus opener correlation.
Private Const NEW_CONTEXT_CORRELATION_OPENER As String = "originalOpener"
Private Const NEW_CONTEXT_CORRELATION_BASELINE As String = "baseline-diff"
Private Const NEW_CONTEXT_SETTLE_MS As Long = 150
Private m_newContextArmed As Boolean
Private m_newContextSeen As Boolean
Private m_newContextAmbiguous As Boolean
Private m_newContextCandidateDestroyed As Boolean
Private m_newContextOwnerDestroyed As Boolean
Private m_newContextOwnerContextId As String
Private m_newContextOwnerClientWindow As String
Private m_newContextId As String
Private m_newContextUrl As String
Private m_newContextOriginalOpener As String
Private m_newContextClientWindow As String
Private m_newContextCorrelationMode As String
Private m_newContextCandidateCount As Long
Private m_newContextForeignIgnoredCount As Long
Private m_newContextDroppedEventsAtArm As Long
Private m_newContextBaseline As Dictionary
' Every context in the owner's top-level tab at arm time. A frame-based page may call
' window.open from a sibling frame, so originalOpener can differ from the clicked frame.
Private m_newContextOwnerTabIds As Dictionary
Private m_newContextOpenerScope As String

' Unified download capture. One engine handles a String XPath, a one-item Array/Collection,
' or multiple triggers. The outer Dictionary is keyed by a protocol correlation key and each
' value is a Dictionary containing one download transaction. Correlation prefers the BiDi
' download UUID; context+navigation is the fallback for builds that omit it (Edge, 2026-08).
' Re-measured 2026-11: Chrome and Edge both report the download UUID (navigation=null).
Private Const DOWNLOAD_CORRELATION_UUID As String = "download"
Private Const DOWNLOAD_CORRELATION_CONTEXT_NAV As String = "context+navigation"
Private Const DOWNLOAD_CORRELATION_UNCORRELATABLE As String = "uncorrelatable"
Private Const DEFAULT_DOWNLOAD_TIMEOUT_MS As Long = 30000
' Retain late download events after an armed batch failure without changing the batch wait.
Private Const DOWNLOAD_FORENSIC_GRACE_MS As Long = 30000
Private m_downloadArmed As Boolean
Private m_downloadOwnerContextId As String
Private m_downloadContextMissWarned As Boolean
Private m_downloadAllowCrossContext As Boolean
Private m_downloadAcceptedContextId As String
Private m_downloadDroppedEventsAtArm As Long
Private m_downloadStartedCount As Long
Private m_downloadUncorrelatableCount As Long
Private m_downloadFirstUncorrelatableContext As String

' The same transaction store is used whether expectedCount is 1 or greater.
Private m_downloadBatchActive As Boolean
Private m_downloadForensicGraceArmed As Boolean
Private m_downloadForensicFailureTick As Currency
Private m_downloadBatchExpectedCount As Long
Private m_downloadBatchDispatchCount As Long
Private m_downloadBatchOverStarted As Boolean
Private m_downloadBatchFirstExtraCorrelationKey As String
Private m_downloadBatchFilenameCollision As Boolean
Private m_downloadBatchCollisionFilename As String
Private m_downloadBatchCollisionFirstCorrelationKey As String
Private m_downloadBatchCollisionSecondCorrelationKey As String
Private m_downloadBatchTransactions As Dictionary

' B1: durable structured snapshot of the most recent download execution failure.
' It is owned by the download batch APIs, independent of live capture
' state, and survives ResetDownloadCaptureState/ClearState until replaced or explicitly cleared.
Private m_lastDownloadFailureDiagnostic As Dictionary
' The optional recorder subscription is independent of batch download capture.
Private m_recDownloadEventsAvailable As Boolean
Private m_recPromptEventsAvailable As Boolean
Private m_recPromptLineCount As Long  ' [USER-PROMPT-*] lines this recording (dialog LEGEND/guidance)

' browser.setDownloadBehavior is browser-side state that may outlive this wrapper/WebSocket.
' Once this wrapper attempts to change it, Shutdown must best-effort clear the global behavior
' before transport teardown. v1 intentionally does not expose userContexts scoping.
Private m_downloadBehaviorCleanupRequired As Boolean
Private m_downloadBehaviorStateUnknown As Boolean

' Native file-chooser interception is target/session state outside the VBA object.
' "MayBeActive" is intentionally conservative: it is set BEFORE the enable command is sent
' so an ambiguous transport failure cannot make us forget a browser-side interception state.
Private m_fileChooserInterceptMayBeActive As Boolean
Private m_fileChooserInterceptSessionId As String
Private m_fileChooserInterceptContextId As String

' Exclusive ownership for wrapper-local one-shot capture state. VBA DoEvents may re-enter this
' object from Application.OnTime, UserForm/worksheet events, Win32 timers, etc. A second
' composite capture operation must be rejected before it can reset the first operation's state.
Private m_exclusiveCaptureOperationOwner As String
' Incremented when Shutdown abandons an owned capture. Re-entered stale continuations must reject
' shared capture state from a later generation before issuing side effects or returning results.
Private m_exclusiveCaptureGeneration As Long

' B4: Fatal Reset must never erase one-shot transaction state while an exclusive capture owns it.
' A fatal reset requested during capture is applied only after the owning operation releases its
' state in its normal success/failure cleanup path.
Private m_fatalResetDeferred As Boolean
Private m_fatalResetDeferredOwner As String
Private m_fatalResetDeferredDroppedArms As String

' Carryover is a one-wait diagnostic hint and never changes consensus.
' Network completion interval model. A response completed within [lo, hi] in page epoch ms:
' lo = request.timings responseEnd (network clock; header receipt for streamed bodies),
' hi = communicator arrival mapped to the page clock plus mapping uncertainty. 0 = unbounded side.
Private m_waitJsonRecords As Collection       ' tracked json/API in this wait: Array(key, relSec, lo, hi)
Private m_renderEvidenceContextId As String   ' browsing context owning the current render-evidence set
Private m_carryoverContextId As String        ' context that produced the one-wait SUSPECT carryover reservation
Private m_lastContentRenderEpochMs As Double  ' latest observed content-render mutation (page epoch ms)
Private Const RENDER_RING_SIZE As Long = 256
Private Const OVERFLOW_RENDER_PATH As String = "DOM:(overflow)" ' content render dropped by the probe list cap; path unknown
Private m_renderEpochRing(0 To 255) As Double ' recent content-render mutations for NET-TO-CONTENT
Private m_renderPathRing(0 To 255) As String
Private m_renderRingCount As Long
Private m_pageEpochOffsetMs As Double         ' page epoch ms minus VBA nowMs, from the latest probe sample
Private m_pageEpochUncertaintyMs As Double    ' half probe round trip of that sample
Private m_pageEpochOffsetKnown As Boolean
Private m_probeObserveStartEpochMs As Double  ' probe (re)install time in the latest sampled document
Private m_hasCarryoverHintForNextWait As Boolean  ' reservation: hand a one-shot NOTE arm to the NEXT wait
Private m_carryoverNoteArmedThisWait As Boolean   ' this wait may emit ONE carryover note (consumed from the reservation)
Private m_carryoverNoteEmittedThisWait As Boolean ' this wait already emitted its one note (1-per-wait cap)

Private Const ERR_BIDI_PROTOCOL As Long = vbObjectError + 1001
Private Const ERR_JS_EXCEPTION As Long = vbObjectError + 1002
Private Const ERR_ACTION_FAILED As Long = vbObjectError + 1003
' Realm routing for tabs that stop answering context-targeted commands (IsRealmRoutedContext).
Private Const CONTEXT_ROUTE_PROBE_MS As Long = 1500
Private Const CONTEXT_ROUTE_CONFIRM_MS As Long = 1000
Private Const REALM_LOCATE_MAX_NODES As Long = 50
Private Const ERR_CONSENSUS_HALT As Long = vbObjectError + 1010  ' Consensus failure: process halted for review
Private Const ERR_CONNECT_FAILED As Long = vbObjectError + 1011 ' WebSocket connection could not be established
Private Const ERR_DOWNLOAD_START_TIMEOUT As Long = vbObjectError + 1020
Private Const ERR_DOWNLOAD_COMPLETION_TIMEOUT As Long = vbObjectError + 1021
Private Const ERR_MAIN_CONTEXT_LOST As Long = vbObjectError + 1023
Private Const ERR_NEW_CONTEXT_TIMEOUT As Long = vbObjectError + 1024
Private Const ERR_NEW_CONTEXT_MULTIPLE As Long = vbObjectError + 1025
Private Const ERR_NEW_CONTEXT_DESTROYED As Long = vbObjectError + 1026
Private Const ERR_REENTRANT_CAPTURE As Long = vbObjectError + 1027
Private Const ERR_DOWNLOAD_BATCH_COUNT_MISMATCH As Long = vbObjectError + 1028
Private Const ERR_DOWNLOAD_BATCH_FILENAME_COLLISION As Long = vbObjectError + 1029
Private Const ERR_SESSION_CONTINUITY_LOST As Long = vbObjectError + 1030 ' transport lost or silently reconnected
Private Const PEER_LIVENESS_PROBE_MS As Long = 3000 ' session.status normally answers in a few ms
' Marker for 604 raised because a MasterWaitEngine segment ran out of its wait budget.
Private Const WAIT_BUDGET_EXHAUSTED_TAG As String = "WaitBudgetExhausted:"
' Upper bound by which best-effort HUD removal may outlive an exhausted wait budget.
Private Const WAIT_CLEANUP_GRACE_MS As Long = 250

Private Enum MainContextState
    MainContextUnbound = 0
    MainContextPinned = 1
    MainContextLost = 2
End Enum

Public Enum BiDiMatchBy
    MatchByUrl = 0
    MatchByTitle = 1
End Enum

Public Enum BiDiContextType
    ContextTypeTab = 0
    ContextTypeWindow = 1
End Enum

Public Enum BiDiElementAction
    ElementActionClick = 0
    ElementActionInput = 1
    ElementActionInputKeys = 2
    ElementActionSelect = 3
    ElementActionSelectText = 4
    ElementActionGetText = 5
    ElementActionGetAttribute = 6
    ElementActionGetProperty = 7
    ElementActionGetOuterHtml = 8
    ElementActionVisibilityCheck = 9
    ElementActionGetRawText = 10
End Enum

Private Enum ElementLocatorKind
    ElementLocatorNone = 0
    ElementLocatorXPath = 1
    ElementLocatorShadowXPath = 2
End Enum

Private Enum waitMode
    WaitMode_UrlContains
    WaitMode_SpaIdle
End Enum
' Extension contracts: result JS uses the Safety Shell; long loops yield and call hb();
' public timeouts use shared validation; wrapper waits yield outside correlation only.

' Download / new-context / file-dialog / navigation-status capture uses class-level state.
' DoEvents inside WaitHeartbeat intentionally keeps Excel responsive, but it can re-enter VBA.
' These helpers make those composite transactions mutually exclusive without disabling the Office
' message pump, and let B4 defer Fatal Reset until the owning transaction has cleaned up.
Private Sub EnterExclusiveCaptureOperation(ByVal methodName As String)
    If Len(m_exclusiveCaptureOperationOwner) > 0 Then
        Err.Raise ERR_REENTRANT_CAPTURE, "BiDi:" & methodName, _
                  "ReentrantCaptureBlocked: '" & methodName & _
                  "' cannot start while '" & m_exclusiveCaptureOperationOwner & _
                  "' owns wrapper capture state. The nested call was rejected before shared " & _
                  "capture state was modified."
    End If

    m_exclusiveCaptureOperationOwner = methodName
End Sub

Private Sub LeaveExclusiveCaptureOperation(ByVal methodName As String)
    If StrComp(m_exclusiveCaptureOperationOwner, methodName, vbBinaryCompare) = 0 Then
        m_exclusiveCaptureOperationOwner = vbNullString

        ' B4: transaction cleanup is complete; a fatal reset deferred during ownership can now
        ' safely clear volatile capture/context state without corrupting the operation in flight.
        If m_fatalResetDeferred Then ApplyDeferredFatalReset
    End If
End Sub

Private Sub RejectIfExclusiveCaptureActive(ByVal methodName As String)
    If Len(m_exclusiveCaptureOperationOwner) = 0 Then Exit Sub

    Err.Raise ERR_REENTRANT_CAPTURE, "BiDi:" & methodName, _
              "ReentrantCaptureBlocked: '" & methodName & _
              "' cannot run while '" & m_exclusiveCaptureOperationOwner & _
              "' owns wrapper capture state."
End Sub

Private Sub RequireCurrentCaptureGeneration(ByVal expectedGeneration As Long, _
                                            ByVal methodName As String, _
                                            Optional ByVal sideEffectDetail As String = "")
    If expectedGeneration = m_exclusiveCaptureGeneration Then Exit Sub

    Dim detail As String
    If Len(sideEffectDetail) > 0 Then detail = " " & sideEffectDetail

    Err.Raise ERR_ACTION_FAILED, "BiDi:" & methodName, _
              "CaptureAbandoned: the transaction was abandoned by Shutdown." & detail
End Sub

Private Sub AbandonExclusiveCaptureForShutdownBestEffort()
    Dim abandonedOwner As String
    abandonedOwner = m_exclusiveCaptureOperationOwner

    Dim hadDeferredFatalReset As Boolean
    hadDeferredFatalReset = m_fatalResetDeferred

    If Len(abandonedOwner) = 0 And Not hadDeferredFatalReset Then Exit Sub

    If Len(abandonedOwner) > 0 Then
        m_exclusiveCaptureGeneration = m_exclusiveCaptureGeneration + 1
    End If

    ' Shutdown itself clears volatile/session state, so a deferred fatal reset has no later
    ' transaction to protect. Drop both ownership and deferred-reset residue before teardown.
    m_exclusiveCaptureOperationOwner = vbNullString
    m_fatalResetDeferred = False
    m_fatalResetDeferredOwner = vbNullString
    m_fatalResetDeferredDroppedArms = vbNullString
    If hadDeferredFatalReset Then m_consecutiveCdpFailures = 0

    On Error Resume Next
    LogSignalLine "[SHUTDOWN-CAPTURE-ABANDON] owner=" & _
                  IIf(Len(abandonedOwner) > 0, abandonedOwner, "(none)") & _
                  " | deferredFatalReset=" & CStr(hadDeferredFatalReset)
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub Class_Initialize()
    Set socket_ = New BiDiSocketCommunicator
    Set m_activeSubscriptions = New Dictionary
    Set m_retiredSubscriptionIds = New Dictionary
    Set m_pendingSubscriptionCleanupIds = New Dictionary
    Set m_cachedRealmIds = New Dictionary
    Set m_validatedContexts = New Dictionary
    Set m_contextRoutes = New Dictionary
    Set m_probeFilterRevisions = New Dictionary
    Set m_probeKnownReadyContexts = New Dictionary
    Set m_reportedInvalidSelectors = New Dictionary
    Set m_autoClickerScriptIds = New Dictionary
    Set m_autoClickerTimeouts = New Dictionary
    Set m_autoClickerGenerations = New Dictionary
    Set m_autoClickerSuppressorScriptIds = New Dictionary
    Set m_autoClickerContainmentRisks = New Dictionary
    m_lastAutoClickerGuardGeneration = 0#
    Set m_blockingPatterns = New Collection
    Set m_newContextBaseline = New Dictionary
    Set m_forensicIncidentLogs = New Collection
    Set m_bodyCapturePatterns = New Collection
    m_mainContextState = MainContextUnbound

    ResetSignalState
    ResetLastSyncState
    m_shutdownCompleted = True
    m_debugMode = True
    m_useTrustedClick = False
    m_useNativeKeys = False
End Sub

Public Property Get Version() As String
    Version = BIDI_WRAPPER_VERSION
End Property

Public Sub ConnectTo(ByVal webSocketUrl As String, _
                     Optional ByVal requireShadowUnlocker As Boolean = False)
    ' Validate before ClearState; otherwise a rejected reconnect can erase wrapper state
    ' while the existing browser/socket session remains live.
    
    If Len(Trim$(webSocketUrl)) = 0 Then
        Err.Raise ERR_CONNECT_FAILED, "BiDiCommandWrapper:ConnectTo", _
            "webSocketUrl is empty. Call caps.EnableBiDiMode BEFORE driver.OpenBrowser, " & _
            "then pass driver.GetWebSocketUrl to ConnectTo."
    End If
    
    If socket_.state = StateConnected Or socket_.state = StateConnecting Then
        Err.Raise ERR_CONNECT_FAILED, "BiDiCommandWrapper:ConnectTo", _
            "The BiDi socket is already connected. Call Shutdown before reconnecting."
    End If
    
    ' Connection plus mandatory subscription is atomic. Shadow Unlocker registration is
    ' best-effort by default, or part of the atomic initialization when explicitly required.
    On Error GoTo InitializationFailed

    ' A previously disconnected transport can still belong to a live BiDi session. Preserve any
    ' subscription IDs whose remote cleanup was not confirmed before dropping local session state.
    CaptureTrackedSubscriptionsForDeferredCleanup

    ResetSessionBoundaryState
    ClearStateCore False

    Dim requestedSessionIdentity As String
    requestedSessionIdentity = GetBiDiSessionIdentity(webSocketUrl)

    Dim attempt As Long
    Dim connected As Boolean
    For attempt = 1 To 3
        connected = socket_.AttemptAutoConnect(webSocketUrl)
        If connected Then Exit For
        If attempt < 3 Then socket_.YieldExecution 250 * attempt, False
    Next attempt

    If Not connected Then
        Err.Raise ERR_CONNECT_FAILED, "BiDiCommandWrapper:ConnectTo", _
            "Failed to establish the BiDi WebSocket connection to: " & webSocketUrl & vbCrLf & _
            "Checks: (1) the URL must use ws:// and point to localhost/127.0.0.1/[::1], " & _
            "(2) it must contain ""/session"" (i.e. a webSocketUrl issued by the driver), " & _
            "(3) the browser/driver session must still be alive."
    End If

    m_shutdownCompleted = False
    m_currentSessionIdentity = requestedSessionIdentity
    ' Bind before the mandatory subscribe: every later command/wait verifies this epoch.
    m_boundConnectionGeneration = socket_.ConnectionGeneration

    ' A normal Shutdown can lose only the acknowledgement, not necessarily the unsubscribe itself.
    ' Reconcile those issued IDs before creating any new subscriptions in the same BiDi session.
    RecoverPendingSubscriptionCleanupOnConnect requestedSessionIdentity
    
    Me.ExecuteSessionSubscribe Array( _
        "log.entryAdded", _
        "browsingContext.navigationStarted", _
        "browsingContext.contextCreated", _
        "browsingContext.contextDestroyed"), , True
    m_contextLifecycleDroppedEventsBaseline = CurrentLifecycleRelevantLossCount()

    ' Hard-reset insurance: a previous VBA project may have died after enabling Chromium's
    ' file-chooser interceptor. Sweep current Chromium page sessions back to disabled.
    ' Unsupported browsers are ignored without failing ConnectTo.
    RecoverResidualFileChooserInterceptionOnConnectBestEffort

    ' Hard-reset insurance for browser.setDownloadBehavior. Unsupported implementations are
    ' accepted; an indeterminate clear leaves download execution blocked until a setter succeeds.
    RecoverResidualDownloadBehaviorOnConnectBestEffort

    Dim shadowErrNum As Long
    Dim shadowErrSrc As String
    Dim shadowErrDesc As String
    If Not TryEnableGlobalShadowUnlocker(shadowErrNum, shadowErrSrc, shadowErrDesc) Then
        If requireShadowUnlocker Then
            If shadowErrNum = 0 Then shadowErrNum = ERR_BIDI_PROTOCOL
            If Len(shadowErrSrc) = 0 Then shadowErrSrc = "BiDi:Protocol:script.addPreloadScript"
            If Len(shadowErrDesc) = 0 Then shadowErrDesc = "Shadow Unlocker registration failed."
            Err.Raise shadowErrNum, shadowErrSrc, shadowErrDesc
        End If

        Debug.Print "BiDi Warning: Shadow Unlocker unavailable; connection continues in best-effort mode. " & _
                    "Source=" & shadowErrSrc & " | " & shadowErrDesc
    End If
    Exit Sub

InitializationFailed:
    Dim initErrNum As Long: initErrNum = Err.Number
    Dim initErrDesc As String: initErrDesc = Err.description
    Dim initErrSrc As String: initErrSrc = Err.source
    Resume InitializationCleanup

InitializationCleanup:
    On Error Resume Next
    m_boundConnectionGeneration = 0

    ' Initialization may already have created session-side state before a later mandatory step
    ' failed. Contain/restore Shadow DOM hooks and release subscriptions while the socket is live.
    Call ReleaseGlobalShadowUnlockerBestEffort
    If Not ReleaseTrackedSubscriptionsBeforeClearBestEffort(2000) Then
        CaptureTrackedSubscriptionsForDeferredCleanup
    End If

    socket_.ForceClose
    ResetSessionBoundaryState
    ClearStateCore False
    m_currentSessionIdentity = vbNullString
    m_shutdownCompleted = True
    On Error GoTo 0

    If Len(initErrSrc) = 0 Then initErrSrc = "BiDiCommandWrapper:ConnectTo"
    Err.Raise initErrNum, initErrSrc, initErrDesc
End Sub

Private Sub Class_Terminate()
    ' Destructor cleanup is intentionally non-raising; the OERN scope covers the whole
    ' procedure because teardown must continue after any individual failure.
    On Error Resume Next

    If Not m_shutdownCompleted Then
        If m_mainContextId <> "" Then
            Call Me.PostScript(GetHudJs("remove"), Nothing, m_mainContextId)
        End If

        ' Default destructor shutdown force-closes the socket. The CDP tunnel is session-bound,
        ' so no acknowledged detach is required on this emergency path.
        Call Shutdown
    End If
    
    If m_debugMode Then
        Debug.Print "BiDiCommandWrapper: Terminated."
    End If
End Sub
Public Property Get GetSocket() As BiDiSocketCommunicator
    Set GetSocket = socket_
End Property

' Liveness check for long gaps (heavy VBA work, manual waits) before the next action.
' True only when the bound transport is still the one ConnectTo subscribed on AND the peer
' answers session.status within timeoutMs. IsConnected alone is cached state and stays True
' for a dead or suspended peer until the next socket I/O. Never raises.
Public Function CheckAlive(Optional ByVal timeoutMs As Long = PEER_LIVENESS_PROBE_MS) As Boolean
    Dim reason As String
    If socket_ Is Nothing Then Exit Function
    If m_boundConnectionGeneration = 0 Then Exit Function
    If IsSessionContinuityLost(reason) Then Exit Function
    If timeoutMs <= 0 Then timeoutMs = PEER_LIVENESS_PROBE_MS

    Dim params As Object: Set params = New Dictionary
    Dim res As String
    Dim probeErr As Long

    On Error Resume Next
    res = socket_.SendCommand("session.status", params, True, timeoutMs)
    probeErr = Err.Number
    Err.Clear
    On Error GoTo 0

    If probeErr <> 0 Then Exit Function
    If InStr(1, res, """result""", vbBinaryCompare) = 0 Then Exit Function
    CheckAlive = Not IsSessionContinuityLost(reason)
End Function

Private Function IsSessionContinuityLost(ByRef reason As String) As Boolean
    reason = vbNullString
    If m_boundConnectionGeneration = 0 Then Exit Function

    If socket_ Is Nothing Then
        reason = "communicator released"
    ElseIf socket_.ConnectionGeneration <> m_boundConnectionGeneration Then
        reason = "transport reconnected (generation " & CStr(m_boundConnectionGeneration) & _
                 " -> " & CStr(socket_.ConnectionGeneration) & "); subscribed events are not " & _
                 "delivered to the new connection"
    ElseIf socket_.state <> StateConnected Then
        reason = "transport is not connected (state=" & CStr(socket_.state) & ")"
    Else
        Exit Function
    End If
    IsSessionContinuityLost = True
End Function

Private Sub AssertSessionContinuity(ByVal source As String)
    Dim reason As String
    If IsSessionContinuityLost(reason) Then
        Err.Raise ERR_SESSION_CONTINUITY_LOST, source, _
            "SessionContinuityLost: " & reason & ". The BiDi session cannot continue on this connection."
    End If
End Sub
Public Property Set SetSocket(ByVal socket As BiDiSocketCommunicator)
    If socket Is Nothing Then
        Err.Raise ERR_ACTION_FAILED, "BiDiCommandWrapper:SetSocket", _
            "The replacement BiDiSocketCommunicator cannot be Nothing."
    End If

    If Not socket_ Is Nothing Then
        If socket_ Is socket Then Exit Property

        Select Case socket_.state
            Case StateConnecting, StateConnected, StateDisconnecting, StateError
                Err.Raise ERR_ACTION_FAILED, "BiDiCommandWrapper:SetSocket", _
                    "Cannot replace the communicator while the current socket may still own " & _
                    "transport resources. Call Shutdown before SetSocket."
        End Select
    End If

    Select Case socket.state
        Case StateConnecting, StateConnected, StateDisconnecting, StateError
            Err.Raise ERR_ACTION_FAILED, "BiDiCommandWrapper:SetSocket", _
                "The replacement communicator must be fully disconnected and free of " & _
                "an error-state transport."
    End Select

    ResetSessionBoundaryState
    ClearState
    Set socket_ = socket
    m_currentSessionIdentity = vbNullString
    m_boundConnectionGeneration = 0
    m_shutdownCompleted = True
End Property

' Compatibility shim: WinSock is the only transport; False is rejected.
Public Property Let UseWinsockTransport(ByVal v As Boolean)
    socket_.UseWinsockTransport = v
End Property

Public Property Get UseWinsockTransport() As Boolean
    UseWinsockTransport = socket_.UseWinsockTransport
End Property

Private Sub DispatchGlobalEvents(ByVal json As Object, Optional ByRef rawText As String = vbNullString)
    If Not json.Exists("method") Then Exit Sub

    Dim method As String
    If Not TryGetScalarTextField(json, "method", method) Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:DispatchGlobalEvents", _
                  "Event 'method' is not a scalar value."
    End If

    ' Blocked requests surface as fetchError. They remain visible to diagnostics but do
    ' not participate in SPA-idle consensus because blocking is browser-side.

    Select Case method
        Case "log.entryAdded"
            Call HandleConsoleLog(json)

        Case "input.fileDialogOpened"
            Call HandleFileDialogOpenedEvent(json)

        Case "browsingContext.downloadWillBegin"
            Call HandleDownloadWillBeginEvent(json)

        Case "browsingContext.downloadEnd"
            Call HandleDownloadEndEvent(json)

        Case "browsingContext.userPromptOpened", "browsingContext.userPromptClosed"
            Call HandleUserPromptEvent(method, json)

        Case "browsingContext.contextCreated"
            Call HandleContextCreatedEvent(json)

        Case "browsingContext.contextDestroyed"
            Call HandleContextDestroyedEvent(json)

        Case "browsingContext.navigationStarted"
            m_navigationDetected = True
            m_navigationContextId = GetPathString(json, "params.context")
            ObserveNavigationStartedForActiveNavigate json
            NoteDiscoveryNavigationStarted json

            If m_cachedRealmIds.Exists(m_navigationContextId) Then
                m_cachedRealmIds.Remove m_navigationContextId
            End If

            ' Navigation invalidates the cached realm and validated-context entry for that context.
            If Not m_validatedContexts Is Nothing Then
                If m_validatedContexts.Exists(m_navigationContextId) Then m_validatedContexts.Remove m_navigationContextId
            End If
            ' A new document gets a fresh realm-routing verdict on its next use.
            If Not m_contextRoutes Is Nothing Then
                If m_contextRoutes.Exists(m_navigationContextId) Then m_contextRoutes.Remove m_navigationContextId
            End If

            ' A new document has no applied VBA-side filter revision until its probe is injected.
            If Not m_probeFilterRevisions Is Nothing Then
                If m_probeFilterRevisions.Exists(m_navigationContextId) Then m_probeFilterRevisions.Remove m_navigationContextId
            End If
            If Not m_probeKnownReadyContexts Is Nothing Then
                If m_probeKnownReadyContexts.Exists(m_navigationContextId) Then m_probeKnownReadyContexts.Remove m_navigationContextId
            End If

            If m_debugMode Then
                If m_navigationContextId = m_mainContextId Then
                    Debug.Print "BiDi: Navigation detected in main context " & _
                                Left$(m_navigationContextId, 16) & "... (Probe pre-invalidated)"
                End If
            End If

        Case "network.responseStarted"
            HandleNavigationResponseStartedEvent json

        Case "network.responseCompleted", "network.fetchError"
            ' responseCompleted carries the same correlated navigation/response fields needed by
            ' the one-shot HTTP-status capture. This permits early release of responseStarted.
            If method = "network.responseCompleted" Then
                HandleNavigationResponseStartedEvent json
            End If

            ' Match every responseCompleted before noise filtering; ignored URLs may still be armed.
            ' Socket arrival time (not dispatch time) prevents queued pre-arm responses from
            ' opening the gate when Discovery processing falls behind. OPTIONS is not API data.
            If method = "network.responseCompleted" And m_sigNetArmed And Not m_sigNetSeen Then
                Dim sigUrl As String: sigUrl = GetPathString(json, "params.response.url")
                Dim sigContext As String: sigContext = GetPathString(json, "params.context")
                If Len(sigUrl) > 0 And UrlMatchesPattern(sigUrl, m_sigNetPattern) Then
                    Dim sigContextless As Boolean
                    sigContextless = (Len(sigContext) = 0 And m_sigNetAllowContextless)
                    If StrComp(sigContext, m_signalOwnerContextId, vbBinaryCompare) = 0 Or sigContextless Then
                        Dim sigArrivalMs As Double: sigArrivalMs = socket_.LastEventArrivalMs
                        Dim sigMethod As String
                        sigMethod = UCase$(Trim$(GetPathString(json, "params.request.method")))
                        Dim sigMethodMatches As Boolean
                        sigMethodMatches = (Len(sigMethod) > 0)
                        If sigMethodMatches Then
                            If Len(m_sigNetExpectedMethod) > 0 Then
                                sigMethodMatches = (StrComp(sigMethod, m_sigNetExpectedMethod, vbBinaryCompare) = 0)
                            Else
                                sigMethodMatches = (StrComp(sigMethod, "OPTIONS", vbBinaryCompare) <> 0)
                            End If
                        End If

                        If sigArrivalMs <= 0# Or sigArrivalMs <= m_sigNetArmMs Then
                            ' Fail closed on missing arrival timestamps. Log once per arm.
                            If Not m_sigNetStaleWarned Then
                                m_sigNetStaleWarned = True
                                LogSignalLine "[SPA-SIGNAL-STALE-SKIP] type=net | key=" & _
                                              NormalizeEndpointKey(sigUrl) & " | method=" & sigMethod & _
                                              " | reason=" & IIf(sigArrivalMs <= 0#, "no-arrival-timestamp", "arrival-before-arm") & _
                                              EventArrivalSuffix()
                            End If
                        ElseIf Not sigMethodMatches Then
                            If Not m_sigNetMethodWarned Then
                                m_sigNetMethodWarned = True
                                LogSignalLine "[SPA-SIGNAL-METHOD-SKIP] type=net | key=" & _
                                              NormalizeEndpointKey(sigUrl) & " | method=" & sigMethod & _
                                              " | expected=" & IIf(Len(m_sigNetExpectedMethod) > 0, m_sigNetExpectedMethod, "non-OPTIONS") & _
                                              EventArrivalSuffix()
                            End If
                        Else
                            m_sigNetSeen = True
                            m_sigNetHitMs = socket_.nowMs()
                            m_sigNetHitKey = NormalizeEndpointKey(sigUrl)
                            m_sigNetContentObserved = False
                            GetCompletionInterval json, m_sigNetLoEpochMs, m_sigNetHiEpochMs
                            Dim sigStatus As String: sigStatus = GetPathString(json, "params.response.status")
                            Dim netQuietDiag As String
                            netQuietDiag = " | quietAtHit=unknown"
                            If m_lastProbeSampleMs > 0 And _
                               StrComp(sigContext, m_lastProbeContextId, vbBinaryCompare) = 0 Then
                                Dim probeSampleAgeMs As Double
                                probeSampleAgeMs = socket_.nowMs() - m_lastProbeSampleMs
                                If probeSampleAgeMs < 0 Then probeSampleAgeMs = 0
                                netQuietDiag = netQuietDiag & _
                                               " | lastPolledQuietMs=" & Format(m_lastProbeQuietMs, "0") & "ms" & _
                                               " | sampleAgeMs=" & Format(probeSampleAgeMs, "0")
                            Else
                                netQuietDiag = netQuietDiag & " | lastPolledQuietMs=unknown"
                            End If
                            LogSignalLine "[SPA-SIGNAL-HIT] type=net | key=" & NormalizeEndpointKey(sigUrl) & _
                                          " | method=" & sigMethod & " | status=" & sigStatus & _
                                          IIf(sigContextless, " | ctx=(empty) | contextlessOptIn=true | attribution=unverified", " | ctx=" & sigContext) & _
                                          netQuietDiag & EventArrivalSuffix()
                        End If
                    ElseIf Not m_sigNetContextMissWarned Then
                        m_sigNetContextMissWarned = True
                        Dim actualSigContext As String: actualSigContext = sigContext
                        If Len(actualSigContext) = 0 Then actualSigContext = "(empty)"
                        LogSignalLine "[SPA-SIGNAL-CTX-MISS] type=net | key=" & _
                                      NormalizeEndpointKey(sigUrl) & _
                                      " | expectedCtx=" & m_signalOwnerContextId & _
                                      " | actualCtx=" & actualSigContext & _
                                      IIf(Len(sigContext) = 0, " | hint=allowContextless-if-worker", "")
                    End If
                End If
            End If

            ' Because blocked fetchError often lacks errorText, URL-pattern matching distinguishes
            ' [BLOCK] from ordinary network failures.
            If m_debugMode And method = "network.fetchError" Then
                Dim blockedUrl As String
                blockedUrl = GetPathString(json, "params.request.url")
                If Len(blockedUrl) > 0 And m_blockingPatterns.Count > 0 Then
                    Dim tok As Variant
                    For Each tok In m_blockingPatterns
                        If UrlMatchesPattern(blockedUrl, CStr(tok)) Then
                            Debug.Print "CDP ResourceBlocking [BLOCK]: " & Left$(blockedUrl, 120)
                            Exit For
                        End If
                    Next
                End If
            End If

    End Select

    If m_isRecording Then
        FormatAndStoreLog json, rawText
    End If
End Sub

Private Sub HandleFileDialogOpenedEvent(ByVal json As Object)
    If Not m_fileDlgArmed Or m_fileDlgSeen Then Exit Sub

    Dim eventCtx As String
    eventCtx = GetPathString(json, "params.context")

    If Len(eventCtx) = 0 Then
        LogSignalLine "[FILE-DIALOG-IGNORED] reason=missing-context"
        Exit Sub
    End If

    If StrComp(eventCtx, m_fileDlgOwnerContextId, vbBinaryCompare) <> 0 Then
        If Not m_fileDlgContextMissWarned Then
            m_fileDlgContextMissWarned = True
            LogSignalLine "[FILE-DIALOG-CTX-MISS] expectedCtx=" & m_fileDlgOwnerContextId & _
                          " | actualCtx=" & eventCtx
        End If
        Exit Sub
    End If

    Dim p As Object
    Set p = GetPathObject(json, "params")
    If p Is Nothing Then
        LogSignalLine "[FILE-DIALOG-IGNORED] reason=missing-params | ctx=" & eventCtx
        Exit Sub
    End If

    ' Validate the event payload before committing capture state. If conversion fails,
    ' the caller can record event loss without leaving the file-dialog state half committed.
    Dim multipleKnown As Boolean
    Dim multipleValue As Boolean
    multipleKnown = p.Exists("multiple")
    If multipleKnown Then multipleValue = CBool(p("multiple"))

    Dim hasElement As Boolean
    Dim sharedId As String
    hasElement = False
    sharedId = vbNullString

    Dim elementRef As Object
    If TryGetObjectField(p, "element", elementRef) Then
        If elementRef.Exists("sharedId") Then
            sharedId = CStr(elementRef("sharedId"))
            hasElement = (Len(sharedId) > 0)
        End If
    End If

    m_fileDlgSeen = True
    m_fileDlgArmed = False
    m_fileDlgMultipleKnown = multipleKnown
    m_fileDlgMultiple = multipleValue
    m_fileDlgHasElement = hasElement
    m_fileDlgSharedId = sharedId

    LogSignalLine "[FILE-DIALOG-HIT] ctx=" & eventCtx & _
                  " | hasElement=" & LCase$(CStr(m_fileDlgHasElement)) & _
                  " | multiple=" & IIf(m_fileDlgMultipleKnown, LCase$(CStr(m_fileDlgMultiple)), "unknown")
End Sub

Private Sub HandleContextCreatedEvent(ByVal json As Object)
    Dim eventCtx As String
    eventCtx = GetPathString(json, "params.context")
    If Len(eventCtx) = 0 Then Exit Sub

    If m_validatedContexts Is Nothing Then Set m_validatedContexts = New Dictionary
    m_validatedContexts(eventCtx) = True

    ' Recorder popup scope must be decided for every context, armed or not.
    If m_capturePopupActions Then NotePopupScopeContextCreated json, eventCtx

    If Not m_newContextArmed Then Exit Sub

    Dim parentId As String
    parentId = GetPathString(json, "params.parent")
    If Len(parentId) > 0 Then Exit Sub

    If Not m_newContextBaseline Is Nothing Then
        If m_newContextBaseline.Exists(eventCtx) Then Exit Sub
    End If

    Dim openerId As String
    openerId = GetPathString(json, "params.originalOpener")

    Dim correlationMode As String
    Dim openerScope As String
    If Len(openerId) > 0 Then
        If StrComp(openerId, m_newContextOwnerContextId, vbBinaryCompare) = 0 Then
            openerScope = "owner"
        ElseIf Not m_newContextOwnerTabIds Is Nothing Then
            If m_newContextOwnerTabIds.Exists(openerId) Then openerScope = "same-tab"
        End If
        If Len(openerScope) = 0 Then
            m_newContextForeignIgnoredCount = m_newContextForeignIgnoredCount + 1
            LogSignalLine "[NEW-CONTEXT-IGNORED] ctx=" & eventCtx & _
                          " | reason=foreign-opener | opener=" & openerId & _
                          " | owner=" & m_newContextOwnerContextId
            Exit Sub
        End If
        correlationMode = NEW_CONTEXT_CORRELATION_OPENER
    Else
        correlationMode = NEW_CONTEXT_CORRELATION_BASELINE
    End If

    If Not m_newContextSeen Then
        m_newContextSeen = True
        m_newContextCandidateCount = 1
        m_newContextId = eventCtx
        m_newContextUrl = GetPathString(json, "params.url")
        m_newContextOriginalOpener = openerId
        m_newContextClientWindow = GetPathString(json, "params.clientWindow")
        m_newContextCorrelationMode = correlationMode
        m_newContextOpenerScope = openerScope

        LogSignalLine "[NEW-CONTEXT-CAPTURED] ctx=" & eventCtx & _
                      " | owner=" & m_newContextOwnerContextId & _
                      " | correlation=" & correlationMode & _
                      " | opener=" & IIf(Len(openerId) > 0, openerId, "(none)") & _
                      IIf(Len(openerScope) > 0, " | openerScope=" & openerScope, "")
        Exit Sub
    End If

    If StrComp(eventCtx, m_newContextId, vbBinaryCompare) = 0 Then Exit Sub

    m_newContextCandidateCount = m_newContextCandidateCount + 1
    m_newContextAmbiguous = True
    m_newContextArmed = False
    LogSignalLine "[NEW-CONTEXT-AMBIGUOUS] firstCtx=" & m_newContextId & _
                  " | secondCtx=" & eventCtx & _
                  " | candidateCount=" & CStr(m_newContextCandidateCount)
End Sub

Private Sub HandleContextDestroyedEvent(ByVal json As Object)
    Dim eventCtx As String
    eventCtx = GetPathString(json, "params.context")
    If Len(eventCtx) = 0 Then Exit Sub

    InvalidateContextState eventCtx, True
    ReleaseDiscoveryNavPause eventCtx
    NoteDiscoveryPromptEnded eventCtx

    ' A popup that closed before its observer check must not log a false ensure-failed.
    If Not m_popupEnsureDue Is Nothing Then
        If m_popupEnsureDue.Exists(eventCtx) Then m_popupEnsureDue.Remove eventCtx
    End If

    ' Closing the separate control tab is a user-initiated stop, not an action in
    ' the recorded page. Leave all cleanup to the normal recording loop/caller.
    If m_isRecording And Len(m_discoveryStopTabContextId) > 0 Then
        If StrComp(eventCtx, m_discoveryStopTabContextId, vbBinaryCompare) = 0 Then
            m_discoveryStopTabDestroyed = True
            If Not m_discoveryStopRequested Then
                m_discoveryStopRequested = True
                PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & _
                                 "s] [DISCOVERY-STOP] source=control-tab-closed | ctx=" & _
                                 eventCtx & EventArrivalSuffix()
            End If
        End If
    End If

    If m_newContextArmed Then
        If StrComp(eventCtx, m_newContextOwnerContextId, vbBinaryCompare) = 0 Then
            m_newContextOwnerDestroyed = True
            LogSignalLine "[NEW-CONTEXT-OWNER-DESTROYED] ctx=" & eventCtx
        End If
    End If

    If m_newContextSeen Then
        If StrComp(eventCtx, m_newContextId, vbBinaryCompare) = 0 Then
            m_newContextCandidateDestroyed = True
            m_newContextArmed = False
            LogSignalLine "[NEW-CONTEXT-CANDIDATE-DESTROYED] ctx=" & eventCtx & _
                          " | owner=" & m_newContextOwnerContextId
        End If
    End If
End Sub

Private Sub InvalidateContextState(ByVal contextId As String, _
                                   Optional ByVal markMainLost As Boolean = True)
    If Len(contextId) = 0 Then Exit Sub

    If Not m_cachedRealmIds Is Nothing Then
        If m_cachedRealmIds.Exists(contextId) Then m_cachedRealmIds.Remove contextId
    End If

    If Not m_validatedContexts Is Nothing Then
        If m_validatedContexts.Exists(contextId) Then m_validatedContexts.Remove contextId
    End If

    If Not m_contextRoutes Is Nothing Then
        If m_contextRoutes.Exists(contextId) Then m_contextRoutes.Remove contextId
    End If

    If Not m_probeFilterRevisions Is Nothing Then
        If m_probeFilterRevisions.Exists(contextId) Then m_probeFilterRevisions.Remove contextId
    End If
    If Not m_probeKnownReadyContexts Is Nothing Then
        If m_probeKnownReadyContexts.Exists(contextId) Then m_probeKnownReadyContexts.Remove contextId
    End If

    If StrComp(m_lastHudCtx, contextId, vbBinaryCompare) = 0 Then
        m_lastHudCtx = ""
        m_lastHudKey = ""
        m_lastHudRetryTick = 0
    End If

    RemoveContextScopedSubscriptionRegistry contextId

    If markMainLost Then MarkMainContextLost contextId
End Sub

Private Sub RemoveContextScopedSubscriptionRegistry(ByVal contextId As String)
    ' Remove dead-context keys from the active delta registry, but retain their server-issued
    ' subscription IDs for the next ClearState/Shutdown unsubscribe.
    If m_activeSubscriptions Is Nothing Then Exit Sub
    If m_activeSubscriptions.Count = 0 Then Exit Sub

    Dim suffix As String
    suffix = "|" & contextId

    Dim keys As Variant
    keys = m_activeSubscriptions.keys

    Dim i As Long
    For i = LBound(keys) To UBound(keys)
        Dim key As String
        key = CStr(keys(i))
        If Len(key) >= Len(suffix) Then
            If StrComp(Right$(key, Len(suffix)), suffix, vbBinaryCompare) = 0 Then
                Dim retiredId As String
                retiredId = CStr(m_activeSubscriptions(key))
                EnsureRetiredSubscriptionRegistry
                If Len(retiredId) > 0 Then
                    If Not m_retiredSubscriptionIds.Exists(retiredId) Then _
                        m_retiredSubscriptionIds.Add retiredId, True
                End If
                m_activeSubscriptions.Remove key
            End If
        End If
    Next i
End Sub

Private Sub ResetNewContextCaptureState()
    m_newContextArmed = False
    m_newContextSeen = False
    m_newContextAmbiguous = False
    m_newContextCandidateDestroyed = False
    m_newContextOwnerDestroyed = False
    m_newContextOwnerContextId = ""
    m_newContextOwnerClientWindow = ""
    m_newContextId = ""
    m_newContextUrl = ""
    m_newContextOriginalOpener = ""
    m_newContextClientWindow = ""
    m_newContextCorrelationMode = ""
    m_newContextCandidateCount = 0
    m_newContextForeignIgnoredCount = 0
    m_newContextDroppedEventsAtArm = 0
    Set m_newContextBaseline = New Dictionary
    Set m_newContextOwnerTabIds = New Dictionary
    m_newContextOpenerScope = ""
End Sub

Private Sub ArmNewContextCapture(ByVal ownerContextId As String, _
                                        ByVal captureGeneration As Long, _
                                        ByVal methodName As String)
    ResetNewContextCaptureState

    Dim rawTree As String
    rawTree = ExecuteBiDiCommand("browsingContext.getTree", New Dictionary, True)
    RequireCurrentCaptureGeneration captureGeneration, methodName

    Dim tree As Object
    Set tree = ValidateProtocolResponse(rawTree, "browsingContext.getTree")

    Dim contexts As Collection
    Set contexts = GetPathObject(tree, "result.contexts")
    If contexts Is Nothing Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:ArmNewContextCapture", _
                  "browsingContext.getTree returned no top-level context list."
    End If

    ReconcileContextTreeCache contexts

    Dim ownerInfo As Dictionary
    Set ownerInfo = FindContextInfoExactId(contexts, ownerContextId)
    If ownerInfo Is Nothing Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:ArmNewContextCapture", _
                  "Owner context is no longer present: " & ownerContextId
    End If

    Dim ctx As Dictionary
    For Each ctx In contexts
        Dim existingId As String
        existingId = GetPathString(ctx, "context")
        If Len(existingId) > 0 Then m_newContextBaseline(existingId) = True

        ' Record the whole tab (top-level node + all frames) that contains the owner.
        Dim tabIds As New Collection
        Set tabIds = New Collection
        CollectDiscoveryActionContextIds ctx, tabIds
        Dim tabId As Variant, ownerInTab As Boolean
        ownerInTab = False
        For Each tabId In tabIds
            If StrComp(CStr(tabId), ownerContextId, vbBinaryCompare) = 0 Then ownerInTab = True
        Next tabId
        If ownerInTab Then
            For Each tabId In tabIds
                m_newContextOwnerTabIds(CStr(tabId)) = True
            Next tabId
        End If
    Next ctx

    ' Drain events accumulated during getTree while the local capture arm is still down.
    ' This narrows the stale baseline-diff window without adding a queue watermark.
    ProcessRecorderQueue
    RequireCurrentCaptureGeneration captureGeneration, methodName

    m_newContextOwnerContextId = ownerContextId
    m_newContextOwnerClientWindow = GetPathString(ownerInfo, "clientWindow")
    m_newContextDroppedEventsAtArm = CurrentLifecycleRelevantLossCount()
    m_newContextArmed = True
    LogSignalLine "[NEW-CONTEXT-ARM] owner=" & ownerContextId & _
                  " | baselineCount=" & CStr(m_newContextBaseline.Count) & _
                  " | droppedBase=" & CStr(m_newContextDroppedEventsAtArm)
End Sub

Private Function NewContextDroppedEventsSinceArm() As Long
    Dim delta As Long
    delta = CurrentLifecycleRelevantLossCount() - m_newContextDroppedEventsAtArm
    If delta < 0 Then delta = 0
    NewContextDroppedEventsSinceArm = delta
End Function

Private Sub WaitForNewContextCapture(ByVal timeoutMs As Long, _
                                     ByVal methodName As String, _
                                     ByVal captureGeneration As Long)
    Dim startTick As Currency
    startTick = socket_.NowTicks()

    Dim settleTick As Currency
    Dim settleStarted As Boolean

    Do
        ProcessRecorderQueue
        RequireCurrentCaptureGeneration captureGeneration, methodName, _
            "The trigger click may already have been dispatched and a new browsing context may " & _
            "already exist; do not blindly retry the operation."

        Dim droppedSinceArm As Long
        droppedSinceArm = NewContextDroppedEventsSinceArm()
        If droppedSinceArm > 0 Then
            LogSignalLine "[NEW-CONTEXT-LOSS] owner=" & m_newContextOwnerContextId & _
                          " | droppedSinceArm=" & CStr(droppedSinceArm)
            m_newContextArmed = False
            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:" & methodName, _
                      "Async event loss occurred after the new-context arm boundary; " & _
                      "exact context capture cannot be guaranteed."
        End If

        If m_newContextAmbiguous Then
            Err.Raise ERR_NEW_CONTEXT_MULTIPLE, "BiDi:" & methodName, _
                      "Multiple new top-level browsing contexts matched one trigger. " & _
                      "The trigger is not replayed. CandidateCount=" & _
                      CStr(m_newContextCandidateCount) & "."
        End If

        If m_newContextCandidateDestroyed Then
            Err.Raise ERR_NEW_CONTEXT_DESTROYED, "BiDi:" & methodName, _
                      "The captured browsing context was destroyed before capture completed."
        End If

        If m_newContextSeen Then
            If Not settleStarted Then
                settleTick = socket_.NowTicks()
                settleStarted = True
            ElseIf socket_.elapsedMs(settleTick) >= NEW_CONTEXT_SETTLE_MS Then
                m_newContextArmed = False
                LogSignalLine "[NEW-CONTEXT-SETTLED] ctx=" & m_newContextId & _
                              " | correlation=" & m_newContextCorrelationMode & _
                              " | candidateCount=" & CStr(m_newContextCandidateCount)
                Exit Sub
            End If
        ElseIf IsTimeout(startTick, CDbl(timeoutMs)) Then
            m_newContextArmed = False

            Dim ownerNote As String
            If m_newContextOwnerDestroyed Then
                ownerNote = " Owner context was destroyed during the wait."
            End If

            LogSignalLine "[NEW-CONTEXT-TIMEOUT] owner=" & m_newContextOwnerContextId & _
                          " | timeoutMs=" & CStr(timeoutMs) & _
                          " | foreignIgnored=" & CStr(m_newContextForeignIgnoredCount) & _
                          " | ownerDestroyed=" & LCase$(CStr(m_newContextOwnerDestroyed))

            Err.Raise ERR_NEW_CONTEXT_TIMEOUT, "BiDi:" & methodName, _
                      "No new top-level browsing context was captured within " & _
                      CStr(timeoutMs) & "ms." & ownerNote & _
                      " ForeignContextsIgnored=" & CStr(m_newContextForeignIgnoredCount) & "."
        End If

        WaitHeartbeat 50
    Loop
End Sub

Private Function BuildNewContextResult() As Dictionary
    Dim result As New Dictionary
    result.Add "context", m_newContextId
    result.Add "url", m_newContextUrl
    result.Add "originalOpener", m_newContextOriginalOpener
    result.Add "clientWindow", m_newContextClientWindow
    result.Add "ownerContext", m_newContextOwnerContextId
    result.Add "ownerClientWindow", m_newContextOwnerClientWindow
    result.Add "correlation", m_newContextCorrelationMode
    result.Add "candidateCount", m_newContextCandidateCount
    result.Add "foreignIgnored", m_newContextForeignIgnoredCount
    result.Add "openerScope", m_newContextOpenerScope

    Dim kind As String
    kind = "unknown"
    If Len(m_newContextOwnerClientWindow) > 0 And Len(m_newContextClientWindow) > 0 Then
        If StrComp(m_newContextOwnerClientWindow, m_newContextClientWindow, vbBinaryCompare) = 0 Then
            kind = "tab"
        Else
            kind = "window"
        End If
    End If
    result.Add "kind", kind

    Set BuildNewContextResult = result
End Function

' Diagnostic formatter preserves missing and explicit JSON null separately.
Private Function GetDownloadDiagnosticField(ByVal params As Object, ByVal key As String) As String
    If params Is Nothing Then
        GetDownloadDiagnosticField = "(missing)"
        Exit Function
    End If

    If Not params.Exists(key) Then
        GetDownloadDiagnosticField = "(missing)"
        Exit Function
    End If

    If IsObject(params(key)) Then
        GetDownloadDiagnosticField = "(object)"
    ElseIf IsNull(params(key)) Then
        GetDownloadDiagnosticField = "(null)"
    Else
        GetDownloadDiagnosticField = CStr(params(key))
    End If
End Function

Private Function DiscoveryDownloadFileName(ByVal pathText As String) As String
    If pathText = "(missing)" Or pathText = "(null)" Then
        DiscoveryDownloadFileName = pathText
        Exit Function
    End If
    Dim slashPos As Long
    Dim backslashPos As Long
    slashPos = InStrRev(pathText, "/")
    backslashPos = InStrRev(pathText, "\")
    If backslashPos > slashPos Then slashPos = backslashPos
    DiscoveryDownloadFileName = Mid$(pathText, slashPos + 1)
End Function

Private Sub AppendDiscoveryDownloadSignal(ByVal line As String)
    If Not m_isRecording Then Exit Sub
    PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & "s] " & line
End Sub

Private Function DiscoveryDownloadEventsStatus() As String
    DiscoveryDownloadEventsStatus = "unavailable"
    If m_recDownloadEventsAvailable Then DiscoveryDownloadEventsStatus = "on"
End Function

Private Function TryGetDownloadCorrelationValue(ByVal p As Object, _
                                                ByVal key As String, _
                                                ByRef Value As String) As Boolean
    If Not TryGetScalarTextField(p, key, Value) Then Exit Function
    TryGetDownloadCorrelationValue = (Len(Value) > 0)
End Function

Private Function TryBuildDownloadBatchCorrelationKey(ByVal p As Object, _
                                                     ByVal eventCtx As String, _
                                                     ByRef correlationKey As String, _
                                                     ByRef correlationMode As String, _
                                                     ByRef downloadId As String, _
                                                     ByRef navigationId As String) As Boolean
    correlationKey = vbNullString
    correlationMode = DOWNLOAD_CORRELATION_UNCORRELATABLE
    downloadId = vbNullString
    navigationId = vbNullString

    If TryGetDownloadCorrelationValue(p, "download", downloadId) Then
        correlationMode = DOWNLOAD_CORRELATION_UUID
        correlationKey = "D|" & downloadId
        TryBuildDownloadBatchCorrelationKey = True
        Exit Function
    End If

    If TryGetDownloadCorrelationValue(p, "navigation", navigationId) Then
        correlationMode = DOWNLOAD_CORRELATION_CONTEXT_NAV
        correlationKey = "N|" & eventCtx & "|" & navigationId
        TryBuildDownloadBatchCorrelationKey = True
    End If
End Function

Private Function FindDownloadBatchCorrelationKeyBySuggestedFilename( _
                    ByVal suggestedFilename As String) As String
    If Len(suggestedFilename) = 0 Then Exit Function
    If m_downloadBatchTransactions Is Nothing Then Exit Function

    Dim key As Variant
    Dim tx As Dictionary
    Dim existingFilename As String

    For Each key In m_downloadBatchTransactions.keys
        Set tx = m_downloadBatchTransactions(key)
        If tx.Exists("suggestedFilename") Then
            existingFilename = CStr(tx("suggestedFilename"))
            If Len(existingFilename) > 0 Then
                ' Chromium download destinations are Windows paths in the supported SeleniumVBA
                ' environment, so filename collision detection is intentionally case-insensitive.
                If StrComp(existingFilename, suggestedFilename, vbTextCompare) = 0 Then
                    FindDownloadBatchCorrelationKeyBySuggestedFilename = CStr(key)
                    Exit Function
                End If
            End If
        End If
    Next key
End Function

Private Function AcceptDownloadBatchContext(ByVal eventCtx As String, _
                                            ByVal isStartEvent As Boolean) As Boolean
    ' Strict mode preserves the historical behavior: only the trigger context is accepted.
    If Not m_downloadAllowCrossContext Then
        AcceptDownloadBatchContext = _
            (StrComp(eventCtx, m_downloadOwnerContextId, vbBinaryCompare) = 0)
        Exit Function
    End If

    ' Cross-context mode latches the context of the first accepted download start.
    ' Terminal events must then come from that same context.
    If Len(m_downloadAcceptedContextId) = 0 Then
        If Not isStartEvent Then Exit Function

        m_downloadAcceptedContextId = eventCtx
        LogSignalLine "[DOWNLOAD-BATCH-CROSS-CTX-LATCH] triggerCtx=" & _
                      m_downloadOwnerContextId & _
                      " | downloadCtx=" & m_downloadAcceptedContextId
        AcceptDownloadBatchContext = True
        Exit Function
    End If

    AcceptDownloadBatchContext = _
        (StrComp(eventCtx, m_downloadAcceptedContextId, vbBinaryCompare) = 0)
End Function

Private Sub HandleDownloadBatchWillBeginEvent(ByVal json As Object, ByVal p As Object)
    If Not m_downloadBatchActive Or Not m_downloadArmed Then Exit Sub

    Dim eventCtx As String
    eventCtx = GetPathString(json, "params.context")
    If Len(eventCtx) = 0 Then
        LogSignalLine "[DOWNLOAD-BATCH-WILL-BEGIN-IGNORED] reason=missing-context"
        Exit Sub
    End If

    If Not AcceptDownloadBatchContext(eventCtx, True) Then
        If Not m_downloadContextMissWarned Then
            m_downloadContextMissWarned = True
            LogSignalLine "[DOWNLOAD-BATCH-CTX-MISS] expectedCtx=" & m_downloadOwnerContextId & _
                          " | acceptedCtx=" & m_downloadAcceptedContextId & _
                          " | actualCtx=" & eventCtx
        End If
        Exit Sub
    End If

    Dim correlationKey As String
    Dim correlationMode As String
    Dim downloadId As String
    Dim navigationId As String
    If Not TryBuildDownloadBatchCorrelationKey(p, eventCtx, correlationKey, correlationMode, downloadId, navigationId) Then
        m_downloadUncorrelatableCount = m_downloadUncorrelatableCount + 1
        If Len(m_downloadFirstUncorrelatableContext) = 0 Then
            m_downloadFirstUncorrelatableContext = eventCtx
        End If
        LogSignalLine "[DOWNLOAD-BATCH-WILL-BEGIN-IGNORED] reason=uncorrelatable | ctx=" & eventCtx & _
                      " | count=" & CStr(m_downloadUncorrelatableCount)
        Exit Sub
    End If

    If m_downloadBatchTransactions Is Nothing Then Set m_downloadBatchTransactions = New Dictionary

    ' Duplicate delivery of the same protocol identity must not create another transaction.
    If m_downloadBatchTransactions.Exists(correlationKey) Then
        LogSignalLine "[DOWNLOAD-BATCH-WILL-BEGIN-IGNORED] reason=duplicate-correlation | key=" & correlationKey
        Exit Sub
    End If

    Dim suggestedFilename As String
    suggestedFilename = GetPathString(json, "params.suggestedFilename")

    ' A second transaction with the same browser-suggested filename is unsafe when a global
    ' destination folder is active: measured Edge behavior can report complete for both while
    ' leaving only the last artifact at that path. Latch the first observed collision. The second
    ' transaction is still registered because it has already started in the browser.
    Dim collisionFirstKey As String
    collisionFirstKey = FindDownloadBatchCorrelationKeyBySuggestedFilename(suggestedFilename)

    Dim tx As New Dictionary
    tx.Add "correlationKey", correlationKey
    tx.Add "correlationMode", correlationMode
    tx.Add "context", eventCtx
    tx.Add "downloadId", downloadId
    tx.Add "navigationId", navigationId
    tx.Add "suggestedFilename", suggestedFilename
    tx.Add "url", GetPathString(json, "params.url")
    tx.Add "state", "started"
    tx.Add "startedSeen", True
    tx.Add "endSeen", False
    tx.Add "status", vbNullString
    tx.Add "filePath", vbNullString

    m_downloadBatchTransactions.Add correlationKey, tx
    m_downloadStartedCount = m_downloadBatchTransactions.Count

    If Len(collisionFirstKey) > 0 And Not m_downloadBatchFilenameCollision Then
        m_downloadBatchFilenameCollision = True
        m_downloadBatchCollisionFilename = suggestedFilename
        m_downloadBatchCollisionFirstCorrelationKey = collisionFirstKey
        m_downloadBatchCollisionSecondCorrelationKey = correlationKey

        LogSignalLine "[DOWNLOAD-BATCH-FILENAME-COLLISION] filename=" & suggestedFilename & _
                      " | firstKey=" & collisionFirstKey & _
                      " | secondKey=" & correlationKey
    End If

    If m_downloadStartedCount > m_downloadBatchExpectedCount Then
        m_downloadBatchOverStarted = True
        If Len(m_downloadBatchFirstExtraCorrelationKey) = 0 Then
            m_downloadBatchFirstExtraCorrelationKey = correlationKey
        End If
    End If

    LogSignalLine "[DOWNLOAD-BATCH-START-ACCEPTED] key=" & correlationKey & _
                  " | ctx=" & eventCtx & _
                  " | correlation=" & correlationMode & _
                  " | count=" & CStr(m_downloadStartedCount) & _
                  " | expected=" & CStr(m_downloadBatchExpectedCount)
End Sub

Private Sub HandleDownloadBatchEndEvent(ByVal json As Object, ByVal p As Object)
    If Not m_downloadBatchActive Then Exit Sub

    Dim eventCtx As String
    eventCtx = GetPathString(json, "params.context")
    If Len(eventCtx) = 0 Then
        LogSignalLine "[DOWNLOAD-BATCH-END-IGNORED] reason=missing-context"
        Exit Sub
    End If

    If Not AcceptDownloadBatchContext(eventCtx, False) Then
        LogSignalLine "[DOWNLOAD-BATCH-END-CTX-MISS] expectedCtx=" & m_downloadOwnerContextId & _
                      " | acceptedCtx=" & m_downloadAcceptedContextId & _
                      " | actualCtx=" & eventCtx
        Exit Sub
    End If

    Dim correlationKey As String
    Dim correlationMode As String
    Dim downloadId As String
    Dim navigationId As String
    If Not TryBuildDownloadBatchCorrelationKey(p, eventCtx, correlationKey, correlationMode, downloadId, navigationId) Then
        LogSignalLine "[DOWNLOAD-BATCH-END-IGNORED] reason=uncorrelatable | ctx=" & eventCtx
        Exit Sub
    End If

    If m_downloadBatchTransactions Is Nothing Then Exit Sub
    If Not m_downloadBatchTransactions.Exists(correlationKey) Then
        LogSignalLine "[DOWNLOAD-BATCH-END-IGNORED] reason=unknown-correlation | key=" & correlationKey
        Exit Sub
    End If

    Dim tx As Dictionary
    Set tx = m_downloadBatchTransactions(correlationKey)
    If CBool(tx("endSeen")) Then
        LogSignalLine "[DOWNLOAD-BATCH-END-IGNORED] reason=duplicate-terminal | key=" & correlationKey
        Exit Sub
    End If

    Dim terminalStatus As String
    If Not TryGetDownloadCorrelationValue(p, "status", terminalStatus) Then
        LogSignalLine "[DOWNLOAD-BATCH-END-IGNORED] reason=missing-status | key=" & correlationKey
        Exit Sub
    End If

    Select Case LCase$(terminalStatus)
        Case "complete", "canceled"
        Case Else
            LogSignalLine "[DOWNLOAD-BATCH-END-IGNORED] reason=unknown-status | key=" & correlationKey & _
                          " | status=" & terminalStatus
            Exit Sub
    End Select

    Dim filePath As String
    Call TryGetDownloadCorrelationValue(p, "filepath", filePath)

    tx("endSeen") = True
    tx("status") = terminalStatus
    tx("filePath") = filePath
    tx("state") = LCase$(terminalStatus)

    ' Keep the full browser-reported path in local diagnostics, not in the AI timeline.
    LogSignalLine "[DOWNLOAD-BATCH-END-MATCHED] key=" & correlationKey & _
                  " | status=" & terminalStatus & _
                  " | filepath=" & filePath, skipTimeline:=True
    AppendDiscoveryDownloadSignal "[DOWNLOAD-BATCH-END-MATCHED] key=" & correlationKey & _
                  " | status=" & terminalStatus & _
                  " | filepath=" & DiscoveryDownloadFileName(filePath)
End Sub

Private Function DownloadBatchTerminalCount() As Long
    If m_downloadBatchTransactions Is Nothing Then Exit Function

    Dim key As Variant
    Dim tx As Dictionary
    For Each key In m_downloadBatchTransactions.keys
        Set tx = m_downloadBatchTransactions(key)
        If CBool(tx("endSeen")) Then DownloadBatchTerminalCount = DownloadBatchTerminalCount + 1
    Next key
End Function

Private Function AllDownloadBatchTransactionsTerminal() As Boolean
    If m_downloadBatchTransactions Is Nothing Then Exit Function
    If m_downloadBatchTransactions.Count <> m_downloadBatchExpectedCount Then Exit Function

    Dim key As Variant
    Dim tx As Dictionary
    For Each key In m_downloadBatchTransactions.keys
        Set tx = m_downloadBatchTransactions(key)
        If Not CBool(tx("endSeen")) Then Exit Function
    Next key

    AllDownloadBatchTransactionsTerminal = True
End Function

Private Sub ResetDownloadBatchState()
    m_downloadBatchActive = False
    m_downloadBatchExpectedCount = 0
    m_downloadBatchDispatchCount = 0
    m_downloadBatchOverStarted = False
    m_downloadBatchFirstExtraCorrelationKey = vbNullString
    m_downloadBatchFilenameCollision = False
    m_downloadBatchCollisionFilename = vbNullString
    m_downloadBatchCollisionFirstCorrelationKey = vbNullString
    m_downloadBatchCollisionSecondCorrelationKey = vbNullString
    Set m_downloadBatchTransactions = Nothing
End Sub

Private Sub ArmDownloadBatch(ByVal contextId As String, _
                             ByVal expectedCount As Long, _
                             Optional ByVal allowCrossContext As Boolean = False)
    ResetDownloadCaptureState
    m_downloadOwnerContextId = contextId
    m_downloadAllowCrossContext = allowCrossContext
    m_downloadAcceptedContextId = vbNullString
    m_downloadBatchExpectedCount = expectedCount
    Set m_downloadBatchTransactions = New Dictionary
    m_downloadDroppedEventsAtArm = CurrentDownloadRelevantLossCount()
    m_downloadBatchActive = True
    m_downloadArmed = True
    m_downloadForensicGraceArmed = False
    m_downloadForensicFailureTick = 0

    LogSignalLine "[DOWNLOAD-BATCH-ARM] ctx=" & contextId & _
                  " | expected=" & CStr(expectedCount) & _
                  " | allowCrossContext=" & CStr(allowCrossContext) & _
                  " | droppedBase=" & CStr(m_downloadDroppedEventsAtArm)
End Sub

Private Sub RaiseDownloadBatchCountMismatch(ByVal methodName As String)
    m_downloadArmed = False
    m_downloadBatchActive = False
    Err.Raise ERR_DOWNLOAD_BATCH_COUNT_MISMATCH, "BiDi:" & methodName, _
              "DownloadBatchCountMismatch: more correlatable downloads started than expected. " & _
              "The trigger clicks are not replayed. Expected=" & CStr(m_downloadBatchExpectedCount) & _
              "; Started=" & CStr(m_downloadStartedCount) & _
              "; FirstExtraCorrelationKey=" & _
              IIf(Len(m_downloadBatchFirstExtraCorrelationKey) > 0, m_downloadBatchFirstExtraCorrelationKey, "(none)") & "."
End Sub

Private Sub RaiseDownloadBatchFilenameCollision(ByVal methodName As String)
    m_downloadArmed = False
    m_downloadBatchActive = False
    Err.Raise ERR_DOWNLOAD_BATCH_FILENAME_COLLISION, "BiDi:" & methodName, _
              "DownloadBatchFilenameCollision: multiple downloads in the same batch reported the " & _
              "same suggested filename. Concurrent downloads may target the same destination path " & _
              "and overwrite an earlier artifact. The collision is already browser-observed, so " & _
              "already-started downloads may have modified disk. Remaining trigger clicks are not " & _
              "dispatched after the collision is observed. Filename=" & _
              IIf(Len(m_downloadBatchCollisionFilename) > 0, m_downloadBatchCollisionFilename, "(missing)") & _
              "; FirstCorrelationKey=" & _
              IIf(Len(m_downloadBatchCollisionFirstCorrelationKey) > 0, m_downloadBatchCollisionFirstCorrelationKey, "(none)") & _
              "; SecondCorrelationKey=" & _
              IIf(Len(m_downloadBatchCollisionSecondCorrelationKey) > 0, m_downloadBatchCollisionSecondCorrelationKey, "(none)") & "."
End Sub

Private Sub WaitForDownloadBatch(ByVal timeoutMs As Long, _
                                 ByVal methodName As String, _
                                 ByVal captureGeneration As Long)
    Dim stageTick As Currency
    stageTick = socket_.NowTicks()

    ' Stage 1: collect exactly the expected number of correlatable starts. All trigger clicks have
    ' already been dispatched, but no download completion has been awaited, so transfers can overlap.
    Do
        ProcessRecorderQueue
        RequireCurrentCaptureGeneration captureGeneration, methodName, _
            "Trigger clicks may already have been dispatched and downloads may already have " & _
            "started; do not blindly retry the operation."

        Dim downloadLossStart As Long
        downloadLossStart = DownloadDroppedEventsSinceArm()
        If downloadLossStart > 0 Then
            m_downloadArmed = False
            m_downloadBatchActive = False
            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:" & methodName, _
                      "Async event loss occurred while waiting for download batch start; reliable " & _
                      "batch correlation cannot be determined. The trigger clicks are not replayed. " & _
                      "AsyncEventsDroppedSinceArm=" & CStr(downloadLossStart) & "."
        End If

        If m_downloadBatchFilenameCollision Then
            RaiseDownloadBatchFilenameCollision methodName
        End If

        If m_downloadBatchOverStarted Or m_downloadStartedCount > m_downloadBatchExpectedCount Then
            RaiseDownloadBatchCountMismatch methodName
        End If

        If m_downloadStartedCount = m_downloadBatchExpectedCount Then
            ' Freeze the start set after draining the current recorder queue. Terminal events for
            ' accepted transactions continue to be processed while the batch remains active.
            m_downloadArmed = False
            Exit Do
        End If

        If IsTimeout(stageTick, CDbl(timeoutMs)) Then
            m_downloadArmed = False
            m_downloadBatchActive = False
            Err.Raise ERR_DOWNLOAD_START_TIMEOUT, "BiDi:" & methodName, _
                      "DownloadBatchStartTimeout: expected " & CStr(m_downloadBatchExpectedCount) & _
                      " correlatable downloads but accepted " & CStr(m_downloadStartedCount) & _
                      " within " & CStr(timeoutMs) & "ms. The trigger clicks are not replayed. " & _
                      "UncorrelatableStarts=" & CStr(m_downloadUncorrelatableCount) & _
                      "; AsyncQueueDepthAtTimeout=" & CStr(DownloadEventQueueDepth()) & "."
        End If
        WaitHeartbeat 50
    Loop

    stageTick = socket_.NowTicks()

    ' Stage 2: wait for every accepted transaction to reach a browser-authoritative terminal state.
    Do
        ProcessRecorderQueue
        RequireCurrentCaptureGeneration captureGeneration, methodName, _
            "Downloads may already have started or completed; do not blindly retry the operation."

        Dim downloadLossCompletion As Long
        downloadLossCompletion = DownloadDroppedEventsSinceArm()
        If downloadLossCompletion > 0 Then
            m_downloadBatchActive = False
            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:" & methodName, _
                      "Async event loss occurred while waiting for download batch completion; reliable " & _
                      "batch results cannot be determined. Downloads may already exist on disk. " & _
                      "AsyncEventsDroppedSinceArm=" & CStr(downloadLossCompletion) & "."
        End If

        If m_downloadBatchFilenameCollision Then RaiseDownloadBatchFilenameCollision methodName
        If m_downloadBatchOverStarted Then RaiseDownloadBatchCountMismatch methodName
        If AllDownloadBatchTransactionsTerminal() Then Exit Sub

        If IsTimeout(stageTick, CDbl(timeoutMs)) Then
            m_downloadBatchActive = False
            Err.Raise ERR_DOWNLOAD_COMPLETION_TIMEOUT, "BiDi:" & methodName, _
                      "DownloadBatchCompletionTimeout: only " & CStr(DownloadBatchTerminalCount()) & _
                      " of " & CStr(m_downloadBatchExpectedCount) & _
                      " downloads reached complete/canceled within " & CStr(timeoutMs) & "ms. " & _
                      "The trigger clicks are not replayed. AsyncQueueDepthAtTimeout=" & _
                      CStr(DownloadEventQueueDepth()) & "."
        End If
        WaitHeartbeat 50
    Loop
End Sub

Private Function BuildDownloadBatchResult() As Dictionary
    Dim result As New Dictionary
    Dim downloads As New Dictionary
    Dim completeCount As Long
    Dim canceledCount As Long

    If Not m_downloadBatchTransactions Is Nothing Then
        Dim key As Variant
        Dim tx As Dictionary
        Dim snapshot As Dictionary

        For Each key In m_downloadBatchTransactions.keys
            Set tx = m_downloadBatchTransactions(key)
            Set snapshot = CloneFlatDictionary(tx)
            downloads.Add CStr(key), snapshot

            Select Case LCase$(CStr(tx("status")))
                Case "complete": completeCount = completeCount + 1
                Case "canceled": canceledCount = canceledCount + 1
            End Select
        Next key
    End If

    If completeCount = m_downloadBatchExpectedCount And canceledCount = 0 Then
        result.Add "status", "complete"
    Else
        result.Add "status", "failed"
    End If

    result.Add "expectedCount", m_downloadBatchExpectedCount
    result.Add "dispatchCount", m_downloadBatchDispatchCount
    result.Add "startedCount", m_downloadStartedCount
    result.Add "terminalCount", DownloadBatchTerminalCount()
    result.Add "completeCount", completeCount
    result.Add "canceledCount", canceledCount
    result.Add "context", m_downloadOwnerContextId
    result.Add "asyncEventsDroppedSinceArm", DownloadDroppedEventsSinceArm()
    result.Add "downloads", downloads

    Set BuildDownloadBatchResult = result
End Function

Private Function NormalizeDownloadTriggerXpaths(ByVal triggerXpaths As Variant, _
                                                ByVal methodName As String) As Collection
    Dim result As New Collection
    Dim Item As Variant
    Dim s As String

    On Error GoTo InvalidInput

    If IsObject(triggerXpaths) Then
        If TypeName(triggerXpaths) <> "Collection" Then GoTo InvalidInput
        For Each Item In triggerXpaths
            If IsObject(Item) Or IsNull(Item) Then GoTo InvalidInput
            s = Trim$(CStr(Item))
            If Len(s) = 0 Then GoTo InvalidInput
            result.Add s
        Next Item
    ElseIf IsArray(triggerXpaths) Then
        Dim i As Long
        For i = LBound(triggerXpaths) To UBound(triggerXpaths)
            Item = triggerXpaths(i)
            If IsObject(Item) Or IsNull(Item) Then GoTo InvalidInput
            s = Trim$(CStr(Item))
            If Len(s) = 0 Then GoTo InvalidInput
            result.Add s
        Next i
    Else
        If IsNull(triggerXpaths) Then GoTo InvalidInput
        s = Trim$(CStr(triggerXpaths))
        If Len(s) = 0 Then GoTo InvalidInput
        result.Add s
    End If

    If result.Count = 0 Then GoTo InvalidInput
    Set NormalizeDownloadTriggerXpaths = result
    Exit Function

InvalidInput:
    Err.Raise ERR_ACTION_FAILED, "BiDi:" & methodName, _
              "triggerXpaths must be a non-empty String, Variant array, or Collection of non-empty XPath strings."
End Function


Private Sub HandleDownloadWillBeginEvent(ByVal json As Object)
    ReleaseDiscoveryNavPause GetPathString(json, "params.context")
    Dim p As Object
    Set p = GetPathObject(json, "params")
    If p Is Nothing Then
        LogSignalLine "[DOWNLOAD-WILL-BEGIN-IGNORED] reason=missing-params"
        Exit Sub
    End If

    Dim rawLine As String
    rawLine = "[DOWNLOAD-WILL-BEGIN] ctx=" & GetDownloadDiagnosticField(p, "context") & _
              " | download=" & GetDownloadDiagnosticField(p, "download") & _
              " | navigation=" & GetDownloadDiagnosticField(p, "navigation") & _
              " | filename=" & GetDownloadDiagnosticField(p, "suggestedFilename") & _
              " | url=" & GetDownloadDiagnosticField(p, "url")
    LogSignalLine rawLine, skipTimeline:=True
    If m_isRecording Then
        AppendDiscoveryDownloadSignal "[DOWNLOAD-WILL-BEGIN] ctx=" & GetDownloadDiagnosticField(p, "context") & _
            " | download=" & GetDownloadDiagnosticField(p, "download") & _
            " | navigation=" & GetDownloadDiagnosticField(p, "navigation") & _
            " | filename=" & GetDownloadDiagnosticField(p, "suggestedFilename") & _
            " | url=" & NormalizeEndpointKey(GetDownloadDiagnosticField(p, "url"))
    End If

    HandleDownloadBatchWillBeginEvent json, p
End Sub

Private Sub HandleDownloadEndEvent(ByVal json As Object)
    Dim p As Object
    Set p = GetPathObject(json, "params")
    If p Is Nothing Then
        LogSignalLine "[DOWNLOAD-END-IGNORED] reason=missing-params"
        Exit Sub
    End If

    Dim rawLine As String
    rawLine = "[DOWNLOAD-END] ctx=" & GetDownloadDiagnosticField(p, "context") & _
              " | download=" & GetDownloadDiagnosticField(p, "download") & _
              " | navigation=" & GetDownloadDiagnosticField(p, "navigation") & _
              " | status=" & GetDownloadDiagnosticField(p, "status") & _
              " | filepath=" & GetDownloadDiagnosticField(p, "filepath")
    LogSignalLine rawLine, skipTimeline:=True

    If m_isRecording Then
        AppendDiscoveryDownloadSignal "[DOWNLOAD-END] ctx=" & GetDownloadDiagnosticField(p, "context") & _
            " | download=" & GetDownloadDiagnosticField(p, "download") & _
            " | navigation=" & GetDownloadDiagnosticField(p, "navigation") & _
            " | status=" & GetDownloadDiagnosticField(p, "status") & _
            " | filepath=" & DiscoveryDownloadFileName(GetDownloadDiagnosticField(p, "filepath"))
    End If

    HandleDownloadBatchEndEvent json, p
End Sub

Private Sub ResetDownloadCaptureState()
    ResetDownloadBatchState
    m_downloadArmed = False
    m_downloadOwnerContextId = vbNullString
    m_downloadContextMissWarned = False
    m_downloadAllowCrossContext = False
    m_downloadAcceptedContextId = vbNullString
    m_downloadDroppedEventsAtArm = 0
    m_downloadStartedCount = 0
    m_downloadUncorrelatableCount = 0
    m_downloadFirstUncorrelatableContext = vbNullString
End Sub

Private Function DownloadDroppedEventsSinceArm() As Long
    Dim delta As Long
    delta = CurrentDownloadRelevantLossCount() - m_downloadDroppedEventsAtArm
    If delta < 0 Then delta = 0
    DownloadDroppedEventsSinceArm = delta
End Function

Private Function DownloadEventQueueDepth() As Long
    ' Mechanical diagnostic only. A nonzero value means events remain in the bounded FIFO at
    ' the observation point; zero does not prove the observer was fully caught up.
    DownloadEventQueueDepth = socket_.EventQueueDepth
End Function

Private Function ClassifyDownloadFailureKind(ByVal errNum As Long, _
                                             ByVal errDesc As String, _
                                             ByVal captureInitialized As Boolean) As String
    Select Case errNum
        Case ERR_DOWNLOAD_START_TIMEOUT
            ClassifyDownloadFailureKind = "start-timeout"
            Exit Function
        Case ERR_DOWNLOAD_COMPLETION_TIMEOUT
            ClassifyDownloadFailureKind = "completion-timeout"
            Exit Function
        Case ERR_DOWNLOAD_BATCH_COUNT_MISMATCH
            ClassifyDownloadFailureKind = "batch-count-mismatch"
            Exit Function
        Case ERR_DOWNLOAD_BATCH_FILENAME_COLLISION
            ClassifyDownloadFailureKind = "batch-filename-collision"
            Exit Function
    End Select

    If InStr(1, errDesc, "Async event loss occurred while waiting for download batch start", vbTextCompare) > 0 Then
        ClassifyDownloadFailureKind = "event-loss-start"
    ElseIf InStr(1, errDesc, "Async event loss occurred while waiting for download batch completion", vbTextCompare) > 0 Then
        ClassifyDownloadFailureKind = "event-loss-completion"
    ElseIf captureInitialized Then
        ClassifyDownloadFailureKind = "post-arm-failure"
    Else
        ClassifyDownloadFailureKind = "pre-arm-failure"
    End If
End Function

Private Sub CaptureLastDownloadFailureDiagnostic(ByVal errNum As Long, _
                                                 ByVal errSrc As String, _
                                                 ByVal errDesc As String, _
                                                 ByVal captureInitialized As Boolean)
    ' This routine runs from an active error handler. It must never replace the primary failure.
    On Error Resume Next

    Dim droppedSinceArm As Long
    Dim queueDepth As Long
    droppedSinceArm = -1
    queueDepth = -1

    If captureInitialized And Not socket_ Is Nothing Then
        Err.Clear
        droppedSinceArm = DownloadDroppedEventsSinceArm()
        If Err.Number <> 0 Then
            droppedSinceArm = -1
            Err.Clear
        End If

        queueDepth = DownloadEventQueueDepth()
        If Err.Number <> 0 Then
            queueDepth = -1
            Err.Clear
        End If
    End If

    Dim d As New Dictionary
    d.Add "errorNumber", errNum
    d.Add "errorSource", errSrc
    d.Add "errorDescription", errDesc
    d.Add "failureKind", ClassifyDownloadFailureKind(errNum, errDesc, captureInitialized)
    d.Add "captureInitialized", captureInitialized
    d.Add "ownerContext", m_downloadOwnerContextId
    d.Add "allowCrossContext", m_downloadAllowCrossContext
    d.Add "acceptedDownloadContext", m_downloadAcceptedContextId
    d.Add "uncorrelatableStarts", m_downloadUncorrelatableCount
    d.Add "firstUncorrelatableContext", m_downloadFirstUncorrelatableContext
    d.Add "asyncEventsDroppedSinceArm", droppedSinceArm
    d.Add "eventQueueDepthAtFailure", queueDepth
    d.Add "batchActive", m_downloadBatchActive
    d.Add "batchExpectedCount", m_downloadBatchExpectedCount
    d.Add "batchDispatchCount", m_downloadBatchDispatchCount
    If m_downloadBatchTransactions Is Nothing Then
        d.Add "batchStartedCount", 0
        d.Add "batchTerminalCount", 0
    Else
        d.Add "batchStartedCount", m_downloadBatchTransactions.Count
        d.Add "batchTerminalCount", DownloadBatchTerminalCount()
    End If
    d.Add "batchOverStarted", m_downloadBatchOverStarted
    d.Add "batchFirstExtraCorrelationKey", m_downloadBatchFirstExtraCorrelationKey
    d.Add "batchFilenameCollision", m_downloadBatchFilenameCollision
    d.Add "batchCollisionFilename", m_downloadBatchCollisionFilename
    d.Add "batchCollisionFirstCorrelationKey", m_downloadBatchCollisionFirstCorrelationKey
    d.Add "batchCollisionSecondCorrelationKey", m_downloadBatchCollisionSecondCorrelationKey

    Set m_lastDownloadFailureDiagnostic = d
    ' Arming precedes dispatch. Include ambiguous post-arm failures even when
    ' the click acknowledgement never arrived; do not claim a click occurred.
    If captureInitialized And Not socket_ Is Nothing Then
        ' Ignore nonfatal diagnostic errors when checking the fresh timestamp call.
        Err.Clear
        m_downloadForensicFailureTick = socket_.NowTicks()
        If Err.Number = 0 Then m_downloadForensicGraceArmed = True
        Err.Clear
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function CloneFlatDictionary(ByVal source As Dictionary) As Dictionary
    If source Is Nothing Then Exit Function

    Dim snapshot As New Dictionary
    Dim key As Variant
    For Each key In source.keys
        snapshot.Add CStr(key), source(key)
    Next key

    Set CloneFlatDictionary = snapshot
End Function

' Returns a detached structured snapshot of the most recent download execution failure.
' Nothing means no failure has been captured since construction or the last explicit clear.
Public Function GetLastDownloadFailureDiagnostic() As Dictionary
    If m_lastDownloadFailureDiagnostic Is Nothing Then Exit Function
    Set GetLastDownloadFailureDiagnostic = CloneFlatDictionary(m_lastDownloadFailureDiagnostic)
End Function

Public Sub ClearLastDownloadFailureDiagnostic()
    RejectIfExclusiveCaptureActive "ClearLastDownloadFailureDiagnostic"
    Set m_lastDownloadFailureDiagnostic = Nothing
End Sub

' Sends the global browser.setDownloadBehavior command. This v1 helper intentionally does not
' expose userContexts because that scope remains unmeasured in the current Download evidence set.
Private Sub SetGlobalDownloadBehavior(ByVal behaviorType As String, _
                                      Optional ByVal destinationFolder As String = vbNullString, _
                                      Optional ByVal clearBehavior As Boolean = False)
    Dim params As New Dictionary

    If clearBehavior Then
        params.Add "downloadBehavior", Null
    Else
        Dim behavior As New Dictionary
        behavior.Add "type", behaviorType
        If StrComp(behaviorType, "allowed", vbBinaryCompare) = 0 Then
            behavior.Add "destinationFolder", destinationFolder
        End If
        params.Add "downloadBehavior", behavior
    End If

    ' Set conservatively before dispatch. A definite protocol rejection restores the prior
    ' state; only an ambiguous outcome keeps the browser-side state marked unknown.
    Dim previousCleanupRequired As Boolean
    Dim previousStateUnknown As Boolean
    previousCleanupRequired = m_downloadBehaviorCleanupRequired
    previousStateUnknown = m_downloadBehaviorStateUnknown

    m_downloadBehaviorCleanupRequired = True
    m_downloadBehaviorStateUnknown = True

    On Error GoTo failed

    Dim strRes As String
    strRes = ExecuteBiDiCommand("browser.setDownloadBehavior", params, True, _
                                allowAmbiguousRetry:=False, allowContextRetarget:=False)

    Dim parsed As Object
    Set parsed = ValidateProtocolResponse(strRes, "browser.setDownloadBehavior")

    m_downloadBehaviorStateUnknown = False
    If clearBehavior Then m_downloadBehaviorCleanupRequired = False
    Exit Sub

failed:
    Dim savedErrNum As Long: savedErrNum = Err.Number
    Dim savedErrSrc As String: savedErrSrc = Err.source
    Dim savedErrDesc As String: savedErrDesc = Err.description

    If IsUnsupportedDownloadBehaviorError(savedErrNum, savedErrSrc, savedErrDesc) Then
        m_downloadBehaviorCleanupRequired = False
        m_downloadBehaviorStateUnknown = False
    ElseIf Not IsAmbiguousDispatchFailure(savedErrNum, savedErrSrc, savedErrDesc) Then
        m_downloadBehaviorCleanupRequired = previousCleanupRequired
        m_downloadBehaviorStateUnknown = previousStateUnknown
    End If

    Err.Raise savedErrNum, savedErrSrc, savedErrDesc
End Sub

' Sets the global BiDi download destination for the current browser session. The folder is resolved
' through WebShared so OneDrive/SharePoint-backed VBA projects use their local synchronized path.
Public Sub SetDownloadFolder(ByVal folderPath As String)
    Dim resolvedFolder As String
    resolvedFolder = WebShared.getFullLocalPath(folderPath, targetExists:=True)

    Dim fso As New FileSystemObject
    If Not fso.FolderExists(resolvedFolder) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:SetDownloadFolder", _
                  "Download destination folder does not exist: " & resolvedFolder
    End If

    SetGlobalDownloadBehavior "allowed", resolvedFolder
    If m_debugMode Then Debug.Print "BiDi: Download behavior set to allowed. Destination=" & resolvedFolder
End Sub

' Denies downloads globally for the current browser session. A resulting canceled transaction is
' aggregated by the download batch transaction into the returned result.
Public Sub SetDownloadDenied()
    SetGlobalDownloadBehavior "denied"
    If m_debugMode Then Debug.Print "BiDi: Download behavior set to denied."
End Sub

' Clears this wrapper's global BiDi download behavior override and restores browser/default policy.
Public Sub ClearDownloadBehavior()
    SetGlobalDownloadBehavior vbNullString, clearBehavior:=True
    If m_debugMode Then Debug.Print "BiDi: Download behavior cleared."
End Sub

Private Function ClearDownloadBehaviorBestEffort(Optional ByVal emitWarning As Boolean = True) As Boolean
    If Not m_downloadBehaviorCleanupRequired Then
        ClearDownloadBehaviorBestEffort = True
        Exit Function
    End If

    Dim localErrNum As Long
    Dim localErrDesc As String

    On Error Resume Next
    Err.Clear
    ClearDownloadBehavior
    localErrNum = Err.Number
    localErrDesc = Err.description
    Err.Clear
    On Error GoTo 0

    If localErrNum = 0 Then
        ClearDownloadBehaviorBestEffort = True
    ElseIf emitWarning And m_debugMode Then
        Debug.Print "BiDi CRITICAL: browser.setDownloadBehavior cleanup could not be confirmed. " & _
                    "Reconnect to the same browser session and clear the behavior before further downloads. " & _
                    "Error #" & CStr(localErrNum) & ": " & localErrDesc
    End If
End Function

' Executes one or more XPath download triggers through the shared transaction engine.
' triggerXpaths accepts one String XPath, a Variant array, or a Collection of XPath strings.
' With searchShadow, an item may be a nested Array (scope chain):
'   ExecuteDownloads Array(Array("//my-panel", "//a[@id='dl']")), searchShadow:=True
Public Function ExecuteDownloads(ByVal triggerXpaths As Variant, _
                                 Optional ByVal searchTimeoutMs As Long = 10000, _
                                 Optional ByVal timeoutMs As Long = DEFAULT_DOWNLOAD_TIMEOUT_MS, _
                                 Optional ByVal contextId As String = "", _
                                 Optional ByVal allowCrossContext As Boolean = False, _
                                 Optional ByVal searchShadow As Boolean = False, _
                                 Optional ByVal requireUnlocker As Boolean = False) As Dictionary
    Const METHOD_NAME As String = "ExecuteDownloads"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME)

    Dim triggers As Collection
    If kind = ElementLocatorShadowXPath Then
        Set triggers = NormalizeShadowDownloadTriggers(triggerXpaths, METHOD_NAME)
    Else
        Set triggers = NormalizeDownloadTriggerXpaths(triggerXpaths, METHOD_NAME)
    End If

    Set ExecuteDownloads = ExecuteDownloadsCore( _
        kind, triggers, searchTimeoutMs, timeoutMs, contextId, _
        METHOD_NAME, allowCrossContext)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

' Runs the download batch transaction for XPath trigger locators.
Private Function ExecuteDownloadsCore(ByVal triggerLocatorKind As ElementLocatorKind, _
                                      ByVal triggers As Collection, _
                                      ByVal searchTimeoutMs As Long, _
                                      ByVal timeoutMs As Long, _
                                      ByVal contextId As String, _
                                      ByVal callerName As String, _
                                      Optional ByVal allowCrossContext As Boolean = False) As Dictionary
    Dim methodName As String
    methodName = callerName

    Dim exclusiveCaptureEntered As Boolean
    EnterExclusiveCaptureOperation methodName
    exclusiveCaptureEntered = True

    Dim captureGeneration As Long
    captureGeneration = m_exclusiveCaptureGeneration

    On Error GoTo failed

    ' A new download attempt supersedes any prior batch-failure grace period.
    m_downloadForensicGraceArmed = False
    m_downloadForensicFailureTick = 0
    ResetDownloadCaptureState

    Dim downloadCaptureInitialized As Boolean
    Dim vTimeout As Long
    vTimeout = SanitizeMs(timeoutMs, "timeoutMs", DEFAULT_DOWNLOAD_TIMEOUT_MS, 1)

    Dim targetCtx As String
    targetCtx = ResolveTargetContext(contextId)

    If m_downloadBehaviorStateUnknown Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:" & methodName, _
                  "DownloadBehaviorStateUnknown: browser.setDownloadBehavior cleanup could not " & _
                  "be confirmed. Call SetDownloadFolder, SetDownloadDenied, or " & _
                  "ClearDownloadBehavior before starting another download."
    End If

    Dim carryoverDiagnosticActive As Boolean
    Dim carryDomSeenBefore As Boolean
    Dim carryNetSeenBefore As Boolean
    Dim carryVisSeenBefore As Boolean
    carryoverDiagnosticActive = BeginSignalCarryoverDiagnostic( _
        methodName, targetCtx, carryDomSeenBefore, carryNetSeenBefore, carryVisSeenBefore)

    Me.ExecuteSessionSubscribe Array( _
        "browsingContext.downloadWillBegin", _
        "browsingContext.downloadEnd"), , True
    RequireCurrentCaptureGeneration captureGeneration, methodName

    ' Resolve every trigger before arming so a locator failure causes no download side effect.
    Dim resolvedTriggerIds As New Collection
    Dim trigger As Variant
    For Each trigger In triggers
        resolvedTriggerIds.Add ResolveElementSharedId( _
            triggerLocatorKind, trigger, targetCtx, searchTimeoutMs, methodName, _
            preferVisible:=PrefersVisibleTarget("click"))
        RequireCurrentCaptureGeneration captureGeneration, methodName
    Next trigger

    ProcessRecorderQueue
    RequireCurrentCaptureGeneration captureGeneration, methodName
    ArmDownloadBatch targetCtx, resolvedTriggerIds.Count, allowCrossContext
    downloadCaptureInitialized = True

    Dim triggerSharedId As Variant
    Dim clickArgs As Collection
    Dim clickResult As String
    Dim clickErrNum As Long
    Dim clickErrSrc As String
    Dim clickErrDesc As String

    For Each triggerSharedId In resolvedTriggerIds
        ProcessRecorderQueue
        RequireCurrentCaptureGeneration captureGeneration, methodName, _
            IIf(m_downloadBatchDispatchCount > 0, _
                "Earlier trigger clicks may already have been dispatched and downloads may already " & _
                "have started; do not blindly retry the operation.", vbNullString)
        If m_downloadBatchFilenameCollision Then RaiseDownloadBatchFilenameCollision methodName

        Set clickArgs = NewElementArgs(CStr(triggerSharedId))

        On Error Resume Next
        Err.Clear
        clickResult = PerformTrustedClick(targetCtx, clickArgs, vTimeout)
        clickErrNum = Err.Number
        clickErrSrc = Err.source
        clickErrDesc = Err.description
        Err.Clear
        On Error GoTo failed

        RequireCurrentCaptureGeneration captureGeneration, methodName, _
            "The trigger click may already have been dispatched and a download may already have " & _
            "started; do not blindly retry the operation."

        If clickErrNum <> 0 Then
            ProcessRecorderQueue
            m_downloadArmed = False
            m_downloadBatchActive = False
            Err.Raise clickErrNum, clickErrSrc, clickErrDesc
        End If

        m_downloadBatchDispatchCount = m_downloadBatchDispatchCount + 1

        ProcessRecorderQueue
        RequireCurrentCaptureGeneration captureGeneration, methodName, _
            "Trigger clicks may already have been dispatched and downloads may already have " & _
            "started; do not blindly retry the operation."
        If m_downloadBatchFilenameCollision Then RaiseDownloadBatchFilenameCollision methodName
    Next triggerSharedId

    WaitForDownloadBatch vTimeout, methodName, captureGeneration

    EndSignalCarryoverDiagnostic methodName, carryoverDiagnosticActive, carryDomSeenBefore, carryNetSeenBefore, carryVisSeenBefore

    Dim result As Dictionary
    RequireCurrentCaptureGeneration captureGeneration, methodName, _
        "Downloads may already have started or completed; do not blindly retry the operation."
    Set result = BuildDownloadBatchResult()

    m_downloadBatchActive = False
    LeaveExclusiveCaptureOperation methodName
    exclusiveCaptureEntered = False

    Set ExecuteDownloadsCore = result
    Exit Function

failed:
    Dim savedErrNum As Long: savedErrNum = Err.Number
    Dim savedErrSrc As String: savedErrSrc = Err.source
    Dim savedErrDesc As String: savedErrDesc = Err.description

    Resume DownloadFailureCleanup

DownloadFailureCleanup:
    On Error Resume Next
    CaptureLastDownloadFailureDiagnostic savedErrNum, savedErrSrc, savedErrDesc, downloadCaptureInitialized
    m_downloadArmed = False
    m_downloadBatchActive = False
    EndSignalCarryoverDiagnostic methodName, carryoverDiagnosticActive, carryDomSeenBefore, carryNetSeenBefore, carryVisSeenBefore
    If exclusiveCaptureEntered Then LeaveExclusiveCaptureOperation methodName
    On Error GoTo 0

    Err.Raise savedErrNum, savedErrSrc, savedErrDesc
End Function

Public Function GetIframeContextIdByUrl(ByVal partialUrl As String, Optional ByVal timeoutMs As Long = 5000) As String
    Dim vTimeout As Long
    If timeoutMs = 0 Then
        vTimeout = 0
    Else
        vTimeout = SanitizeMs(timeoutMs, "timeoutMs", 5000)
    End If

    Dim startTick As Currency: startTick = socket_.NowTicks()
    Dim ctxId As String, jsonTree As Object, contexts As Collection
    Dim pendingTransient As String, lastLoggedTransient As String

    Do
        Dim strRes As String
        strRes = ExecuteBiDiCommand("browsingContext.getTree", New Dictionary)

        If TryGetPollingResponse(strRes, "browsingContext.getTree", jsonTree, _
                                 pendingTransient, lastLoggedTransient) Then
            Set contexts = GetPathObject(jsonTree, "result.contexts")
            If Not contexts Is Nothing Then
                ctxId = RecursiveFrameSearch(contexts, partialUrl)
                If ctxId <> "" Then
                    GetIframeContextIdByUrl = ctxId
                    Exit Function
                End If
            End If
        End If

        If vTimeout <= 0 Then Exit Do
        WaitHeartbeat SHORT_WAIT_MS
        If IsTimeout(startTick, CDbl(vTimeout)) Then
            RaiseIfPollingEndedOnProtocolError "browsingContext.getTree", pendingTransient
            Err.Raise ERR_ACTION_FAILED, "BiDi:GetIframeContextIdByUrl", _
                      "Iframe context not found within " & vTimeout & _
                      "ms (Target URL pattern: " & partialUrl & ")"
        End If
    Loop

    RaiseIfPollingEndedOnProtocolError "browsingContext.getTree", pendingTransient
End Function

Private Function RecursiveFrameSearch(ByVal contextList As Collection, _
                                      ByVal partialUrl As String, _
                                      Optional ByVal currentDepth As Long = 0) As String
    
    Const MAX_RECURSION_DEPTH As Long = 20
    
    On Error GoTo StackGuard
    
    If currentDepth > MAX_RECURSION_DEPTH Then
        Debug.Print "BiDi Warning: Max recursion depth reached (" & MAX_RECURSION_DEPTH & ")"
        RecursiveFrameSearch = ""
        Exit Function
    End If
    
    Dim ctx As Dictionary
    Dim childRes As String

    For Each ctx In contextList
        If InStr(ctx("url"), partialUrl) > 0 Then
            RecursiveFrameSearch = ctx("context")
            Exit Function
        End If

        Dim childContexts As Object
        If TryGetObjectField(ctx, "children", childContexts) Then
            childRes = RecursiveFrameSearch(childContexts, partialUrl, currentDepth + 1)
            If childRes <> "" Then
                RecursiveFrameSearch = childRes
                Exit Function
            End If
        End If
    Next ctx

    RecursiveFrameSearch = ""
    Exit Function

StackGuard:
    If Err.Number = 28 Then ' Out of stack space
        Debug.Print "BiDi Critical: Stack overflow detected in RecursiveFrameSearch"
        RecursiveFrameSearch = ""
    Else
        Debug.Print "BiDi Error in RecursiveFrameSearch: " & Err.description
        RecursiveFrameSearch = ""
    End If
End Function

Public Function ExecuteFindWindowContextId(ByVal matchType As BiDiMatchBy, _
                                           ByVal matchValue As String, _
                                           Optional ByVal timeoutMs As Long = 5000, _
                                           Optional ByVal waitForComplete As Boolean = True) As String
    If matchType <> MatchByUrl And matchType <> MatchByTitle Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:ExecuteFindWindowContextId", _
                  "matchType must be MatchByUrl or MatchByTitle."
    End If

    Dim vTimeout As Long: vTimeout = SanitizeMs(timeoutMs, "timeoutMs", 5000)
    Dim startTick As Currency: startTick = socket_.NowTicks()
    Dim strRes As String
    Dim jsonTree As Object, ctxList As Collection, ctx As Dictionary
    Dim pendingTransient As String, lastLoggedTransient As String
    Dim candidateCtx As String
    Dim candidateTitle As String
    Dim readyState As String
    Dim isMatch As Boolean

    Do
        strRes = ExecuteBiDiCommand("browsingContext.getTree", New Dictionary)

        If TryGetPollingResponse(strRes, "browsingContext.getTree", jsonTree, _
                                 pendingTransient, lastLoggedTransient) Then
            Set ctxList = GetPathObject(jsonTree, "result.contexts")
            If Not ctxList Is Nothing Then
                For Each ctx In ctxList
                    isMatch = False
                    candidateCtx = vbNullString

                    If Not ctx.Exists("context") Then GoTo NextWindowContext
                    candidateCtx = CStr(ctx("context"))
                    If Len(candidateCtx) = 0 Then GoTo NextWindowContext

                    If matchType = MatchByUrl Then
                        If Not ctx.Exists("url") Then GoTo NextWindowContext
                        isMatch = (InStr(CStr(ctx("url")), matchValue) > 0)
                    Else
                        candidateTitle = vbNullString
                        If Not TryGetWindowContextTitle(candidateCtx, candidateTitle) Then
                            GoTo NextWindowContext
                        End If
                        isMatch = (InStr(candidateTitle, matchValue) > 0)
                    End If

                    If isMatch Then
                        If Not waitForComplete Then
                            ExecuteFindWindowContextId = candidateCtx
                            Exit Function
                        End If

                        readyState = vbNullString
                        If Not TryGetWindowContextReadyState(candidateCtx, readyState) Then
                            GoTo NextWindowContext
                        End If
                        If StrComp(readyState, "complete", vbBinaryCompare) = 0 Then
                            ExecuteFindWindowContextId = candidateCtx
                            Exit Function
                        End If
                    End If
NextWindowContext:
                Next ctx
            End If
        End If

        WaitHeartbeat SHORT_WAIT_MS
        If IsTimeout(startTick, CDbl(vTimeout)) Then
            RaiseIfPollingEndedOnProtocolError "browsingContext.getTree", pendingTransient
            Err.Raise ERR_ACTION_FAILED, "BiDi:ExecuteFindWindowContextId", _
                      "Target window not found within " & vTimeout & _
                      "ms (Match: " & matchValue & ")"
        End If
    Loop
End Function

Private Function TryGetWindowContextTitle(ByVal contextId As String, _
                                          ByRef titleText As String) As Boolean
    On Error GoTo failed

    titleText = ExecuteGetTitleByContextId(contextId)
    TryGetWindowContextTitle = True
    Exit Function

failed:
    Dim errNum As Long: errNum = Err.Number
    Dim errSrc As String: errSrc = Err.source
    Dim errDesc As String: errDesc = Err.description
    Err.Clear

    If IsTransientWindowContextReadError(errNum, errSrc, errDesc) Then
        If m_debugMode Then
            Debug.Print "BiDi: Transient window-context read skipped | phase=title | ctx=" & _
                        Left$(contextId, 16) & "..." & " | " & errDesc
        End If
        Exit Function
    End If

    Err.Raise errNum, errSrc, errDesc
End Function

Private Function TryGetWindowContextReadyState(ByVal contextId As String, _
                                               ByRef readyState As String) As Boolean
    On Error GoTo failed

    readyState = CStr(GetCleanResult(CallScript( _
                    "return document.readyState;", , contextId, _
                    allowAmbiguousRetry:=True)))
    TryGetWindowContextReadyState = True
    Exit Function

failed:
    Dim errNum As Long: errNum = Err.Number
    Dim errSrc As String: errSrc = Err.source
    Dim errDesc As String: errDesc = Err.description
    Err.Clear

    If IsTransientWindowContextReadError(errNum, errSrc, errDesc) Then
        If m_debugMode Then
            Debug.Print "BiDi: Transient window-context read skipped | phase=readyState | ctx=" & _
                        Left$(contextId, 16) & "..." & " | " & errDesc
        End If
        Exit Function
    End If

    Err.Raise errNum, errSrc, errDesc
End Function

Private Function IsTransientWindowContextReadError(ByVal errNum As Long, _
                                                   ByVal errSrc As String, _
                                                   ByVal errDesc As String) As Boolean
    If errNum <> ERR_BIDI_PROTOCOL And _
       errNum <> ERR_ACTION_FAILED And _
       errNum <> ERR_JS_EXCEPTION Then Exit Function

    Dim d As String: d = LCase$(errDesc)

    ' Environment desync covers main-context recovery that ran out of attempts.
    If InStr(d, "inspected target navigated or closed") > 0 Or _
       InStr(d, "environment desync (context lost)") > 0 Or _
       InStr(d, "execution context was destroyed") > 0 Or _
       InStr(d, "document was unloaded") > 0 Or _
       InStr(d, "target navigated") > 0 Or _
       InStr(d, "[no such frame]") > 0 Or _
       InStr(d, "[no such window]") > 0 Or _
       InStr(d, "cannot find context") > 0 Then
        IsTransientWindowContextReadError = True
        Exit Function
    End If

    IsTransientWindowContextReadError = _
        (InStr(d, "context") > 0) And _
        ((InStr(d, "destroyed") > 0) Or _
         (InStr(d, "gone") > 0) Or _
         (InStr(d, "closed") > 0) Or _
         (InStr(d, "not found") > 0))
End Function

Public Function ExecuteOpenNewContext(ByVal triggerXPath As Variant, _
                                      Optional ByVal searchTimeoutMs As Long = 10000, _
                                      Optional ByVal timeoutMs As Long = 10000, _
                                      Optional ByVal ownerContextId As String = "", _
                                      Optional ByVal searchShadow As Boolean = False, _
                                      Optional ByVal requireUnlocker As Boolean = False) As Dictionary
    Const METHOD_NAME As String = "ExecuteOpenNewContext"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, triggerXPath)

    Set ExecuteOpenNewContext = ExecuteOpenNewContextCore( _
        kind, triggerXPath, searchTimeoutMs, timeoutMs, ownerContextId, METHOD_NAME)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

' Runs the new-context capture transaction for XPath trigger locators.
Private Function ExecuteOpenNewContextCore(ByVal triggerLocatorKind As ElementLocatorKind, _
                                           ByVal triggerLocator As Variant, _
                                           ByVal searchTimeoutMs As Long, _
                                           ByVal timeoutMs As Long, _
                                           ByVal ownerContextId As String, _
                                           ByVal callerName As String) As Dictionary
    Dim methodName As String
    methodName = callerName

    Dim exclusiveCaptureEntered As Boolean
    EnterExclusiveCaptureOperation methodName
    exclusiveCaptureEntered = True

    Dim captureGeneration As Long
    captureGeneration = m_exclusiveCaptureGeneration

    On Error GoTo failed

    Dim vTimeout As Long
    vTimeout = SanitizeMs(timeoutMs, "timeoutMs", 10000, 1)

    Dim ownerCtx As String
    ownerCtx = ResolveTargetContext(ownerContextId)
    RequireCurrentCaptureGeneration captureGeneration, methodName

    Dim carryoverDiagnosticActive As Boolean
    Dim carryDomSeenBefore As Boolean
    Dim carryNetSeenBefore As Boolean
    Dim carryVisSeenBefore As Boolean
    carryoverDiagnosticActive = BeginSignalCarryoverDiagnostic( _
        methodName, ownerCtx, carryDomSeenBefore, carryNetSeenBefore, carryVisSeenBefore)

    ' Resolve before arming so lookup cannot consume the capture boundary.
    Dim triggerSharedId As String
    triggerSharedId = ResolveElementSharedId( _
        triggerLocatorKind, triggerLocator, ownerCtx, searchTimeoutMs, methodName, _
        preferVisible:=PrefersVisibleTarget("click"))
    RequireCurrentCaptureGeneration captureGeneration, methodName

    ProcessRecorderQueue
    RequireCurrentCaptureGeneration captureGeneration, methodName
    ArmNewContextCapture ownerCtx, captureGeneration, methodName
    RequireCurrentCaptureGeneration captureGeneration, methodName

    Dim clickArgs As Collection
    Set clickArgs = NewElementArgs(triggerSharedId)

    Dim clickResult As String
    Dim clickErrNum As Long
    Dim clickErrSrc As String
    Dim clickErrDesc As String

    On Error Resume Next
    clickResult = PerformTrustedClick(ownerCtx, clickArgs, vTimeout, False)
    clickErrNum = Err.Number
    clickErrSrc = Err.source
    clickErrDesc = Err.description
    On Error GoTo failed

    RequireCurrentCaptureGeneration captureGeneration, methodName, _
        "The trigger click may already have been dispatched and a new browsing context may " & _
        "already exist; do not blindly retry the operation."

    If clickErrNum <> 0 Then
        Err.Raise clickErrNum, clickErrSrc, clickErrDesc
    End If

    WaitForNewContextCapture vTimeout, methodName, captureGeneration

    Dim result As Dictionary
    RequireCurrentCaptureGeneration captureGeneration, methodName, _
        "The trigger click may already have been dispatched and a new browsing context may " & _
        "already exist; do not blindly retry the operation."
    Set result = BuildNewContextResult()
    ResetNewContextCaptureState
    EndSignalCarryoverDiagnostic methodName, carryoverDiagnosticActive, carryDomSeenBefore, carryNetSeenBefore, carryVisSeenBefore

    LeaveExclusiveCaptureOperation methodName
    exclusiveCaptureEntered = False

    Set ExecuteOpenNewContextCore = result
    Exit Function

failed:
    Dim captureErrNum As Long: captureErrNum = Err.Number
    Dim captureErrSrc As String: captureErrSrc = Err.source
    Dim captureErrDesc As String: captureErrDesc = Err.description
    Resume NewContextFailureCleanup

NewContextFailureCleanup:
    On Error Resume Next
    ResetNewContextCaptureState
    EndSignalCarryoverDiagnostic methodName, carryoverDiagnosticActive, carryDomSeenBefore, carryNetSeenBefore, carryVisSeenBefore
    If exclusiveCaptureEntered Then LeaveExclusiveCaptureOperation methodName
    On Error GoTo 0

    Err.Raise captureErrNum, captureErrSrc, captureErrDesc
End Function

Public Function ExecuteCreateContext(Optional ByVal createType As BiDiContextType = ContextTypeTab) As String
    Dim typeStr As String
    If createType = ContextTypeWindow Then
        typeStr = "window"
    Else
        typeStr = "tab"
    End If

    Dim params As New Dictionary
    params.Add "type", typeStr
    
    Dim strRes As String
    strRes = ExecuteBiDiCommand("browsingContext.create", params, allowAmbiguousRetry:=False)
    
    Dim json As Object
    Set json = ValidateProtocolResponse(strRes, "browsingContext.create")
    ExecuteCreateContext = RequirePathString( _
        json, "result.context", ERR_BIDI_PROTOCOL, _
        "BiDi:Protocol:browsingContext.create", _
        "Successful browsingContext.create response omitted result.context. " & _
        "A browsing context may have been created but cannot be identified.")
End Function

Public Function ExecuteCloseContext(ByVal contextId As String) As String
    Dim wasMain As Boolean
    wasMain = (m_mainContextState = MainContextPinned And _
               StrComp(contextId, m_mainContextId, vbBinaryCompare) = 0)

    Dim params As New Dictionary
    params.Add "context", contextId
    Dim closeRes As String
    closeRes = ExecuteBiDiCommand("browsingContext.close", params, _
                                  allowAmbiguousRetry:=False, allowRecoveryRetry:=False)
    ValidateProtocolResponse closeRes, "browsingContext.close"

    InvalidateContextState contextId, Not wasMain
    If wasMain Then SetMainContextUnbound

    ExecuteCloseContext = closeRes
End Function

Public Function ExecuteGetTitleByContextId(ByVal contextId As String) As String
    Dim strRes As String: strRes = CallScript("return document.title || '';", , contextId, _
                                             allowAmbiguousRetry:=True)
    
    ExecuteGetTitleByContextId = CStr(GetCleanResult(strRes))
End Function

Public Function ExecuteHandleUserPrompt(ByVal Accept As Boolean, Optional ByVal userText As String = "", Optional ByVal contextId As String = "") As String
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    Dim params As New Dictionary
    params.Add "context", targetCtx
    params.Add "accept", Accept
    If Len(userText) > 0 Then params.Add "userText", userText

    ' Preserve dispatch failures before attempting to validate any response text. handleUserPrompt
    ' is state-changing, so an ambiguous transport outcome must never be replaced by a parse error.
    Dim rawRes As String
    Dim commandErr As Long
    Dim commandDesc As String
    Dim commandSrc As String

    On Error Resume Next
    Err.Clear
    rawRes = ExecuteBiDiCommand("browsingContext.handleUserPrompt", params, _
                                allowAmbiguousRetry:=False, allowContextRetarget:=(targetCtx = m_mainContextId))
    commandErr = Err.Number
    commandDesc = Err.description
    commandSrc = Err.source
    On Error GoTo 0

    If commandErr <> 0 Then Err.Raise commandErr, commandSrc, commandDesc

    ExecuteHandleUserPrompt = rawRes

    ' Absence of a prompt is the only expected protocol error. Classify it from the protocol
    ' error field itself rather than from localized/free-form Err.Description text.
    If IsExpectedNoUserPromptResponse(rawRes) Then Exit Function

    ValidateProtocolResponse rawRes, "browsingContext.handleUserPrompt"
End Function

' ---- JS dialogs: answer set before the action ----
' Requires a session created with unhandledPromptBehavior=ignore (SeleniumVBA:
' caps.SetUnhandledPromptBehavior svbaIgnore). An action that opens alert/confirm/prompt does not
' return while the dialog is open, so ExecuteHandleUserPrompt cannot follow it; arm the answer first:
'     bidi.ArmUserPromptAnswer True                 ' OK; False = Cancel; True, "text" for prompt()
'     bidi.ExecuteClick "//button[@id='delete']"
'     If Not bidi.WaitUserPromptAnswer() Then Debug.Print bidi.UserPromptAnswerStatus
'     bidi.DisarmUserPromptAnswer                   ' also on the error path
' The arm answers the first dialog opened in contextId (default: the current target tab) or in a
' frame that tab has when arming. It stays armed until that dialog arrives or
' DisarmUserPromptAnswer, so a dialog opened later by a timer is still answered. userText is sent
' only to prompt(). Dialogs in other tabs are left alone.
Public Sub ArmUserPromptAnswer(ByVal Accept As Boolean, _
                               Optional ByVal userText As String = "", _
                               Optional ByVal contextId As String = "")
    If socket_ Is Nothing Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:ArmUserPromptAnswer", "The wrapper is not connected."
    End If

    Dim targetCtx As String
    targetCtx = ResolveTargetContext(contextId)

    ' The communicator answers from the raw event, so the subscription is all it needs.
    Call Me.ExecuteSessionSubscribe(Array("browsingContext.userPromptOpened", _
                                          "browsingContext.userPromptClosed"), , True)

    ' A dialog reports the frame that opened it, so the tab's current frames are accepted too.
    Dim frameIds As String
    frameIds = UserPromptFrameContextIds(targetCtx)

    socket_.ArmUserPromptAnswer Accept, targetCtx, userText, frameIds
    LogSignalLine "[USER-PROMPT-ARM] accept=" & IIf(Accept, "true", "false") & _
                  " | userTextLen=" & CStr(Len(userText)) & PromptContextSuffix(targetCtx)
End Sub

' "|id|id|" of the frames under topCtx (empty when it has none or getTree fails; the arm then
' covers the top-level document only).
Private Function UserPromptFrameContextIds(ByVal topCtx As String) As String
    On Error GoTo Unavailable
    Dim params As New Dictionary
    params.Add "root", topCtx

    Dim tree As Object
    Set tree = ValidateProtocolResponse( _
        ExecuteBiDiCommand("browsingContext.getTree", params, True), "browsingContext.getTree")

    Dim contexts As Collection
    Set contexts = GetPathObject(tree, "result.contexts")
    If contexts Is Nothing Then Exit Function

    Dim ids As New Collection
    Dim node As Variant
    For Each node In contexts
        If IsObject(node) Then CollectDiscoveryActionContextIds node, ids
    Next node

    Dim s As String
    Dim v As Variant
    For Each v In ids
        If StrComp(CStr(v), topCtx, vbBinaryCompare) <> 0 Then s = s & "|" & CStr(v)
    Next v
    If Len(s) > 0 Then s = s & "|"
    UserPromptFrameContextIds = s
    Exit Function

Unavailable:
    UserPromptFrameContextIds = vbNullString
End Function

Public Sub DisarmUserPromptAnswer()
    If socket_ Is Nothing Then Exit Sub
    Dim before As String
    before = socket_.UserPromptAnswerState
    socket_.DisarmUserPromptAnswer
    If before = "armed" Then
        If socket_.UserPromptOtherContextCount > 0 Then
            LogSignalLine "[USER-PROMPT-DISARM] unused=true | otherContextPrompts=" & _
                          CStr(socket_.UserPromptOtherContextCount) & _
                          " | lastOtherCtx=" & Left$(socket_.UserPromptLastOtherContext, 8)
        Else
            LogSignalLine "[USER-PROMPT-DISARM] unused=true"
        End If
    End If
End Sub

' Receives until the armed answer is acknowledged. True only for state=answered; False on
' timeout, when nothing is armed, or for any other outcome (see UserPromptAnswerStatus).
' Does not disarm.
Public Function WaitUserPromptAnswer(Optional ByVal timeoutMs As Long = 10000) As Boolean
    If socket_ Is Nothing Then Exit Function
    Dim deadline As Double
    deadline = socket_.nowMs() + timeoutMs
    Do
        Select Case socket_.UserPromptAnswerState
            Case "answered"
                WaitUserPromptAnswer = True
                Exit Function
            Case "armed", "sent"
            Case Else
                Exit Function
        End Select
        If socket_.nowMs() >= deadline Then Exit Function
        socket_.IdleReceive 50
        If m_isRecording Then DrainNonBlockingRecorderQueue
    Loop
End Function

' (none) | armed | sent | answered | protocol-error | send-failed | auto-handled | disarmed |
' cleared | hook-error. auto-handled = the session's handler was not ignore, so the browser had
' already closed the dialog and nothing was sent.
Public Property Get UserPromptAnswerState() As String
    If socket_ Is Nothing Then
        UserPromptAnswerState = "(none)"
    Else
        UserPromptAnswerState = socket_.UserPromptAnswerState
    End If
End Property

Public Property Get UserPromptAnswerStatus() As String
    If socket_ Is Nothing Then
        UserPromptAnswerStatus = "state=(none)"
    Else
        UserPromptAnswerStatus = socket_.UserPromptAnswerStatus
    End If
End Property

Private Function IsExpectedNoUserPromptResponse(ByVal jsonRaw As String) As Boolean
    Dim json As Object
    On Error Resume Next
    Set json = WebJsonConverter.ParseJson(jsonRaw)
    Dim parseErr As Long: parseErr = Err.Number
    On Error GoTo 0

    If parseErr <> 0 Or json Is Nothing Then Exit Function

    Dim errType As String
    If Not TryGetScalarTextField(json, "error", errType) Then Exit Function
    errType = LCase$(errType)
    IsExpectedNoUserPromptResponse = _
        (StrComp(errType, "no such alert", vbBinaryCompare) = 0 Or _
         StrComp(errType, "no user prompt", vbBinaryCompare) = 0)
End Function

Public Function ExecuteIsUrlContains(ByVal partialUrl As String, _
                                     Optional ByVal waitNetworkIdle As Boolean = True, _
                                     Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                     Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                     Optional ByVal contextId As String = "") As Boolean
    
    If waitNetworkIdle Then
        If minStableMs = 0 Then minStableMs = DEFAULT_IDLE_STABLE_MS
        If maxTimeoutMs = 0 Then maxTimeoutMs = DEFAULT_IDLE_TIMEOUT_MS
    End If
    ' Exactly 0ms is a deliberate one-shot read only when SPA synchronization is disabled.
    If Not waitNetworkIdle And maxTimeoutMs = 0 Then
        Dim immediateCtx As String
        immediateCtx = ResolveTargetContext(contextId)

        ExecuteIsUrlContains = _
            (InStr(GetCurrentUrl(immediateCtx, True), partialUrl) > 0)
        Exit Function
    End If

    Dim vMinStable As Long: vMinStable = SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS)
    Dim vMaxTimeout As Long: vMaxTimeout = SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS)
    
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    
    Me.ExecuteSessionSubscribe Array("network.responseCompleted", "network.fetchError", "browsingContext.load", "browsingContext.fragmentNavigated")
    
    Dim waitCtx As New Dictionary
    waitCtx.Add "contextId", targetCtx
    waitCtx.Add "partialUrl", partialUrl
    
    Dim isMatched As Boolean
    isMatched = MasterWaitEngine(WaitMode_UrlContains, vMaxTimeout, 200, waitCtx)
    
    If isMatched And waitNetworkIdle Then
        SyncAfterAction targetCtx, vMinStable, vMaxTimeout
    End If

    ExecuteIsUrlContains = isMatched
End Function

 ' A6 truthful HTTP-status contract
' --------------------------------
' Keep the existing public API name and return type. With requireHttpStatus=True (default),
' browsingContext.navigate itself has no HTTP status, so this method temporarily subscribes to
' network.responseStarted and returns only a real correlated main-document response.status.
' Non-HTTP navigation or missing correlation raises HttpStatusUnavailable. With
' requireHttpStatus=False, the same navigation/settlement path succeeds without requesting or
' fabricating an HTTP status and returns vbNullString.
Public Function ExecuteNavigateAndGetStatus(ByVal targetUrl As String, _
                                    Optional ByVal waitNetworkIdle As Boolean = True, _
                                    Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                    Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                    Optional ByVal contextId As String = "", _
                                    Optional ByVal requireHttpStatus As Boolean = True) As String

    Const METHOD_NAME As String = "ExecuteNavigateAndGetStatus"
    Const MAX_NAV_RETRIES As Long = 2

    ' Treat the whole navigation transaction as exclusive so one-shot capture state cannot be
    ' rebound by nested navigation work.
    Dim exclusiveCaptureEntered As Boolean
    EnterExclusiveCaptureOperation METHOD_NAME
    exclusiveCaptureEntered = True

    Dim captureGeneration As Long
    captureGeneration = m_exclusiveCaptureGeneration

    On Error GoTo failed

    If m_navHttpCaptureInProgress Then
        Err.Raise ERR_REENTRANT_CAPTURE, "BiDi:" & METHOD_NAME, _
                  "ReentrantNavigationStatusBlocked: navigation HTTP-status capture state is already active."
    End If

    If requireHttpStatus Then m_navHttpCaptureInProgress = True

    Dim temporaryResponseStartedSubscriptionId As String
    Dim vMinStable As Long
    Dim vMaxTimeout As Long
    Dim targetCtx As String
    vMinStable = SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS)
    vMaxTimeout = SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS)
    targetCtx = ResolveTargetContext(contextId)
    RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME

    ' Log the caller-supplied URL as given; network keys stay normalized.
    If m_isRecording Then LogSignalLine "[NAV-TARGET] url=" & targetUrl

    Dim responseCompletedAvailableForStatus As Boolean

    If Not (m_activeSubscriptions Is Nothing) Then
        responseCompletedAvailableForStatus = _
            m_activeSubscriptions.Exists("network.responseCompleted")
    End If

    If requireHttpStatus Then
        ' TEST F:
        ' When GLOBAL responseCompleted is already available, do not add the temporary
        ' responseStarted subscription. responseCompleted carries the same correlated
        ' navigation/response fields used by HandleNavigationResponseStartedEvent.
        If Not responseCompletedAvailableForStatus Then
            AcquireNavigationResponseStartedSubscription temporaryResponseStartedSubscriptionId
            RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME
        End If

        ' Drain stale events before arming so only events after the arm boundary can satisfy this
        ' transaction.
        ProcessRecorderQueue
        RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME
        ArmNavigationHttpCapture targetCtx
    Else
        ResetNavigationHttpCaptureState
    End If

    Dim modeStr As String
    If waitNetworkIdle Then
        modeStr = "complete"
    Else
        modeStr = "none"
    End If

    Dim attempt As Long
    Dim rawNavigate As String
    Dim navErr As Long
    Dim navDesc As String
    Dim navSrc As String
    Dim navigationAccepted As Boolean
    Dim navigationAcceptedViaSupersession As Boolean

    For attempt = 0 To MAX_NAV_RETRIES
        RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME, _
            IIf(navigationAccepted, _
                "browsingContext.navigate may already have been accepted; do not blindly retry " & _
                "the operation.", vbNullString)
        On Error Resume Next
        Err.Clear
        rawNavigate = ExecuteBrowsingContextNavigate(targetUrl, modeStr, _
                                                     vMinStable, vMaxTimeout, targetCtx)
        navErr = Err.Number
        navDesc = Err.description
        navSrc = Err.source
        Err.Clear
        On Error GoTo failed

        RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME, _
            "browsingContext.navigate may already have been accepted; do not blindly retry the operation."

        If navErr = ERR_CONSENSUS_HALT Then Err.Raise navErr, navSrc, navDesc

        If navErr = 0 Then
            navigationAccepted = True
            Exit For
        End If

        ' Chromium can reject the original browsingContext.navigate after the page itself starts
        ' another navigation. Adopt a proven successor instead of re-sending the target URL.
        If IsConcurrentNavigationSupersession(navErr, navSrc, navDesc) Then
            If TryAdoptConcurrentNavigation( _
                   targetCtx, targetUrl, _
                   waitNetworkIdle, _
                   vMinStable, vMaxTimeout) Then
                navigationAccepted = True
                navigationAcceptedViaSupersession = True
                Exit For
            End If
        End If

        If IsRetryableNavFailure(navDesc) And attempt < MAX_NAV_RETRIES Then
            WaitHeartbeat 1000
            RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME, _
                "browsingContext.navigate may already have been accepted; do not blindly retry " & _
                "the operation."
        Else
            Exit For
        End If
    Next attempt

    If Not navigationAccepted Then
        If navErr = 0 Then navErr = ERR_ACTION_FAILED
        If Len(navSrc) = 0 Then navSrc = "BiDi:" & METHOD_NAME
        If Len(navDesc) = 0 Then navDesc = "Navigation command failed."
        Err.Raise navErr, navSrc, navDesc
    End If

    Dim resultText As String

    If Not requireHttpStatus Then
        resultText = vbNullString
        GoTo succeeded
    End If

    ' Drain buffered correlated network response events before deciding status availability.
    ProcessRecorderQueue
    RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME, _
        "browsingContext.navigate may already have been accepted; do not blindly retry the operation."

    If m_navHttpCaptureStatusKnown Then
        resultText = CStr(m_navHttpCaptureStatus)
        GoTo succeeded
    End If

    Dim statusSource As String
    Dim lossDelta As Long
    lossDelta = NavigationHttpCaptureLossSinceArm()

    If Len(m_navHttpCaptureExpectedNavigationId) = 0 Then
        statusSource = "no-navigation-id"
    ElseIf lossDelta > 0 Then
        statusSource = "correlated-response-not-observed; async-event-loss-present"
    Else
        statusSource = "no-correlated-http-response"
    End If

    Dim navigationOutcomeText As String
    If navigationAcceptedViaSupersession Then
        navigationOutcomeText = "the original browsingContext.navigate was superseded and a later navigation was adopted"
    Else
        navigationOutcomeText = "browsingContext.navigate succeeded"
    End If

    Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
              "HttpStatusUnavailable: " & navigationOutcomeText & _
              ", but no correlated HTTP main-document response status was observed. Source=" & statusSource & _
              "; Navigation=" & m_navHttpCaptureExpectedNavigationId & _
              "; URL=" & m_navHttpCaptureExpectedUrl & "."

succeeded:
    RequireCurrentCaptureGeneration captureGeneration, METHOD_NAME, _
        "browsingContext.navigate may already have been accepted; do not blindly retry the operation."
    ExecuteNavigateAndGetStatus = resultText
    GoTo cleanup

failed:
    Dim savedErrNum As Long
    Dim savedErrSrc As String
    Dim savedErrDesc As String
    savedErrNum = Err.Number
    savedErrSrc = Err.source
    savedErrDesc = Err.description
    Resume cleanup

cleanup:
    ' Cleanup must never replace an already-determined navigation outcome.
    On Error Resume Next

    ReleaseNavigationResponseStartedSubscriptionBestEffort _
        temporaryResponseStartedSubscriptionId
    ResetNavigationSupersessionWatch
    ResetNavigationHttpCaptureState
    m_navHttpCaptureInProgress = False

    If exclusiveCaptureEntered Then
        LeaveExclusiveCaptureOperation METHOD_NAME
        exclusiveCaptureEntered = False
    End If

    Err.Clear
    On Error GoTo 0

    If savedErrNum <> 0 Then
        Err.Raise savedErrNum, savedErrSrc, savedErrDesc
    End If
End Function

' browsingContext.traverseHistory returns before the specification guarantees that
' traversal has completed. The command result is therefore followed by the wrapper's
' bounded URL/SPA synchronization, and callers should still verify a destination-specific
' element when the restored page has a known completion condition.
Public Function ExecuteTraverseHistory(ByVal delta As Long, _
                                       Optional ByVal waitNetworkIdle As Boolean = True, _
                                       Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                       Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                       Optional ByVal contextId As String = "") As String

    ResetLastSyncState
    If delta = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:ExecuteTraverseHistory", _
                  "delta must not be zero. Use -1 for Back or 1 for Forward."
    End If

    Dim vMinStable As Long
    Dim vMaxTimeout As Long
    Dim targetCtx As String
    Dim params As New Dictionary
    Dim strRes As String

    vMinStable = SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS)
    vMaxTimeout = SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS)
    targetCtx = ResolveTargetContext(contextId)

    params.Add "context", targetCtx
    params.Add "delta", delta

    ' History traversal is state-changing. A command-correlation timeout, disconnect, or
    ' context-loss response can mean that the browser already accepted the traversal, so never resend it,
    ' recover it against another context, or retarget it to the current main context.
    strRes = ExecuteBiDiCommand( _
                "browsingContext.traverseHistory", _
                params, _
                allowAmbiguousRetry:=False, _
                allowRecoveryRetry:=False, _
                allowContextRetarget:=False)

    ValidateProtocolResponse strRes, "browsingContext.traverseHistory"

    ' Ordinary settle failure does not undo an accepted history traversal.
    ' TrySyncPhase propagates only ERR_CONSENSUS_HALT.
    Call TrySyncPhase(targetCtx, waitNetworkIdle, vMinStable, vMaxTimeout, True)

    ExecuteTraverseHistory = strRes
End Function

' Resource blocking deliberately uses CDP Network.setBlockedURLs.
' Fetch/BiDi interception would require per-request replies on the shared synchronous
' correlation path, starving SPA-probe polls and risking re-entry. Failing parser-blocking
' subresources can also stall load. Browser-side declarative blocking avoids both.
Private Function EnsureCdpBlockingInitialized() As Boolean
    Dim res As Object
    
    Set res = ExecuteCDPCommand("Network.enable", New Dictionary, True, True)
    EnsureCdpBlockingInitialized = res("Ok")
End Function

Public Function ExecuteEnableResourceBlocking(ByVal patterns As Variant) As String
    Dim params As New Dictionary
    Dim urlList As New Collection
    Dim Item As Variant

    If IsArray(patterns) Then
        For Each Item In patterns: urlList.Add CStr(Item): Next
    Else
        urlList.Add CStr(patterns)
    End If
    params.Add "urls", urlList

    If Not EnsureCdpBlockingInitialized() Then
        ExecuteEnableResourceBlocking = "{""error"":""CDP_INIT_FAILURE"",""message"":""Failed to enable Network domain.""}"
        Exit Function
    End If

    Dim resObj As Object: Set resObj = ExecuteCDPCommand("Network.setBlockedURLs", params, True, True)
    
    If Not resObj("Ok") Then
        ExecuteEnableResourceBlocking = "{""error"":""CDP_FAILURE""}"
    Else
        ' Cache normalized block tokens because Chromium may omit ERR_BLOCKED_BY_CLIENT text
        ' from fetchError events.
        Set m_blockingPatterns = New Collection
        Dim pat As Variant
        For Each pat In urlList
            Dim token As String: token = CStr(pat)
            Do While Len(token) > 0 And (Left$(token, 1) = "*" Or Left$(token, 1) = " ")
                token = Mid$(token, 2)
            Loop
            Do While Len(token) > 0 And (Right$(token, 1) = "*" Or Right$(token, 1) = " ")
                token = Left$(token, Len(token) - 1)
            Loop
            If Len(token) > 0 Then m_blockingPatterns.Add token
        Next
        
        If m_debugMode Then
            Debug.Print "CDP ResourceBlocking: ENABLED. " & urlList.Count & " URL pattern(s) installed."
        End If
        ExecuteEnableResourceBlocking = resObj("Json")
    End If
End Function


' Public compatibility facade. Basic operations delegate to the unified element core.
Public Function ExecuteIsElementVisible(ByVal xpath As Variant, _
                                        Optional ByVal searchTimeoutMs As Long = 10000, _
                                        Optional ByVal waitNetworkIdle As Boolean = False, _
                                        Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                        Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                        Optional ByVal contextId As String = "", _
                                        Optional ByVal searchShadow As Boolean = False, _
                                        Optional ByVal requireUnlocker As Boolean = False) As Boolean
    Const METHOD_NAME As String = "ExecuteIsElementVisible"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    Dim vSearchTimeout As Long
    If searchTimeoutMs = 0 Then
        vSearchTimeout = 0
    Else
        vSearchTimeout = SanitizeMs(searchTimeoutMs, "searchTimeoutMs", 2000)
    End If

    Dim noValue As Variant
    ExecuteIsElementVisible = CBool(ExecuteElementActionCore( _
        kind, xpath, ElementActionVisibilityCheck, False, noValue, _
        vSearchTimeout, True, waitNetworkIdle, _
        SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS), _
        SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS), _
        False, contextId, METHOD_NAME))
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

' visibleOnly:=True (default) returns the text as displayed, like SeleniumVBA GetText: hidden text
' is omitted and line breaks are kept. visibleOnly:=False returns textContent as is, hidden text
' included, with nbsp as a normal space. Up to v8.5 whitespace was collapsed to single spaces.
Public Function ExecuteGetText(ByVal xpath As Variant, _
                               Optional ByVal searchTimeoutMs As Long = 10000, _
                               Optional ByVal contextId As String = "", _
                               Optional ByVal searchShadow As Boolean = False, _
                               Optional ByVal requireUnlocker As Boolean = False, _
                               Optional ByVal visibleOnly As Boolean = True) As String
    Const METHOD_NAME As String = "ExecuteGetText"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    Dim textAction As BiDiElementAction
    If visibleOnly Then textAction = ElementActionGetText Else textAction = ElementActionGetRawText

    Dim noValue As Variant
    ExecuteGetText = CStr(ExecuteElementActionCore( _
        kind, xpath, textAction, False, noValue, _
        searchTimeoutMs, False, False, DEFAULT_IDLE_STABLE_MS, DEFAULT_IDLE_TIMEOUT_MS, _
        False, contextId, METHOD_NAME))
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

Public Function ExecuteGetAttribute(ByVal xpath As Variant, _
                                    ByVal attributeName As String, _
                                    Optional ByVal searchTimeoutMs As Long = 10000, _
                                    Optional ByVal contextId As String = "", _
                                    Optional ByVal searchShadow As Boolean = False, _
                                    Optional ByVal requireUnlocker As Boolean = False) As Variant
    Const METHOD_NAME As String = "ExecuteGetAttribute"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    ExecuteGetAttribute = ExecuteElementActionCore( _
        kind, xpath, ElementActionGetAttribute, True, attributeName, _
        searchTimeoutMs, False, False, DEFAULT_IDLE_STABLE_MS, DEFAULT_IDLE_TIMEOUT_MS, _
        False, contextId, METHOD_NAME)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

Public Function ExecuteGetProperty(ByVal xpath As Variant, _
                                   ByVal propertyName As String, _
                                   Optional ByVal searchTimeoutMs As Long = 10000, _
                                   Optional ByVal contextId As String = "", _
                                   Optional ByVal searchShadow As Boolean = False, _
                                   Optional ByVal requireUnlocker As Boolean = False) As Variant
    Const METHOD_NAME As String = "ExecuteGetProperty"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    ExecuteGetProperty = ExecuteElementActionCore( _
        kind, xpath, ElementActionGetProperty, True, propertyName, _
        searchTimeoutMs, False, False, DEFAULT_IDLE_STABLE_MS, DEFAULT_IDLE_TIMEOUT_MS, _
        False, contextId, METHOD_NAME)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

Public Function ExecuteGetOuterHtml(ByVal xpath As Variant, _
                                    Optional ByVal searchTimeoutMs As Long = 10000, _
                                    Optional ByVal contextId As String = "", _
                                    Optional ByVal searchShadow As Boolean = False, _
                                    Optional ByVal requireUnlocker As Boolean = False) As String
    Const METHOD_NAME As String = "ExecuteGetOuterHtml"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    Dim noValue As Variant
    ExecuteGetOuterHtml = CStr(ExecuteElementActionCore( _
        kind, xpath, ElementActionGetOuterHtml, False, noValue, _
        searchTimeoutMs, False, False, DEFAULT_IDLE_STABLE_MS, DEFAULT_IDLE_TIMEOUT_MS, _
        False, contextId, METHOD_NAME))
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

Private Function NewLocalValue(ByVal valueType As String, ByVal Value As Variant) As Dictionary
    Dim Item As New Dictionary
    Item.Add "type", valueType: Item.Add "value", Value
    Set NewLocalValue = Item
End Function

Private Function NewElementReference(ByVal sharedId As String) As Dictionary
    Dim Item As New Dictionary: Item.Add "sharedId", sharedId
    Set NewElementReference = Item
End Function

Private Function NewElementArgs(ByVal sharedId As String, _
                                Optional ByVal stringValue As Variant) As Collection
    Dim args As New Collection
    args.Add NewElementReference(sharedId)
    If Not IsMissing(stringValue) Then args.Add NewLocalValue("string", CStr(stringValue))
    Set NewElementArgs = args
End Function

' Rebuild element arguments with a fresh sharedId while preserving remaining values.
Private Function ReplaceFirstElementReference(ByVal sourceArgs As Collection, _
                                              ByVal sharedId As String) As Collection
    Dim rebuilt As New Collection
    Dim i As Long

    rebuilt.Add NewElementReference(sharedId)

    For i = 2 To sourceArgs.Count
        If IsObject(sourceArgs(i)) Then
            Dim itemObject As Object
            Set itemObject = sourceArgs(i)
            rebuilt.Add itemObject
        Else
            rebuilt.Add sourceArgs(i)
        End If
    Next i

    Set ReplaceFirstElementReference = rebuilt
End Function

' Only controlled sentinels or protocol-scoped stale errors may trigger re-resolution.
Private Function IsStaleElementFailure(ByVal errNum As Long, _
                                       ByVal errSrc As String, _
                                       ByVal errDesc As String) As Boolean

    If errNum = ERR_ACTION_FAILED Then
        Dim isShellJsError As Boolean
        isShellJsError = _
            (Left$(errSrc, Len("BiDi:JSError:")) = "BiDi:JSError:") Or _
            (Left$(errSrc, Len("BiDi:SafetyTimeout:")) = "BiDi:SafetyTimeout:")

        If isShellJsError Then
            If errDesc = "STALE_ELEMENT" Or _
               errDesc = "STALE_ELEMENT_PRE_INPUT" Or _
               errDesc = "Element is no longer connected." Then
                IsStaleElementFailure = True
                Exit Function
            End If
        End If
    End If

    If errNum <> ERR_BIDI_PROTOCOL Then Exit Function
    If Left$(errSrc, Len("BiDi:Protocol:")) <> "BiDi:Protocol:" Then Exit Function

    Dim d As String
    d = LCase$(errDesc)

    If InStr(d, "stale element reference") > 0 Or _
       InStr(d, "no such node") > 0 Or _
       InStr(d, "node is detached from document") > 0 Or _
       InStr(d, "element is no longer connected") > 0 Then
        IsStaleElementFailure = True
    End If
End Function

Private Sub ValidateDomMemberName(ByVal Value As String, _
                                  ByVal parameterName As String, _
                                  ByVal callerName As String)
    If Len(Value) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, parameterName & " must not be empty."
    End If
    If InStr(Value, Chr$(0)) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  parameterName & " contains a null byte (Chr$(0))."
    End If
End Sub

Private Function RequireBooleanResult(ByVal Value As Variant, _
                                      ByVal callerName As String, _
                                      ByVal resultName As String) As Boolean
    If IsEmpty(Value) Or IsNull(Value) Or IsObject(Value) Or VarType(Value) <> vbBoolean Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "The " & resultName & " result was not a Boolean value."
    End If
    RequireBooleanResult = CBool(Value)
End Function

Private Function RequireStringResult(ByVal Value As Variant, _
                                     ByVal callerName As String, _
                                     ByVal resultName As String) As String
    If IsEmpty(Value) Or IsNull(Value) Or IsObject(Value) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "The " & resultName & " result was not a string value."
    End If
    RequireStringResult = CStr(Value)
End Function

Private Function RequireScalarResult(ByVal Value As Variant, _
                                     ByVal callerName As String, _
                                     ByVal invalidMessage As String) As Variant
    If IsEmpty(Value) Or IsObject(Value) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, invalidMessage
    End If
    RequireScalarResult = Value
End Function

Public Function ExecuteSessionSubscribe(ByVal events As Variant, _
                                         Optional ByVal contexts As Collection = Nothing, _
                                         Optional ByVal Silent As Boolean = False) As String
    Dim eventArray() As String
    Dim i As Long, v As Variant
    Dim lb As Long, ub As Long
    If IsArray(events) Then
        ' Normalize to zero-based; callers may pass Dim x(1 To n) or a negative lower bound.
        lb = LBound(events): ub = UBound(events)
        ReDim eventArray(0 To ub - lb)
        For i = lb To ub
            eventArray(i - lb) = CStr(events(i))
        Next i
    Else
        ReDim eventArray(0)
        eventArray(0) = CStr(events)
    End If

    ' Subscription registry keys include both event and context; an empty context denotes
    ' a global subscription.
    Dim targetCtxs As Collection: Set targetCtxs = New Collection
    Dim c As Variant
    If contexts Is Nothing Then
        targetCtxs.Add ""
    ElseIf contexts.Count = 0 Then
        targetCtxs.Add ""
    Else
        For Each c In contexts
            targetCtxs.Add CStr(c)
        Next c
    End If

    Dim eventsToRequest As Collection, oneCtx As Collection
    Dim params As Dictionary
    Dim finalArr() As String
    Dim strRes As String, subId As String, ctxId As String
    Dim tc As Variant
    Dim lastRes As String: lastRes = "{""status"":""already_subscribed""}"

    ' Delta-subscribe each event/context pair independently to avoid partial-overlap gaps.
    For Each tc In targetCtxs
        ctxId = IIf(CStr(tc) = "", "", "|" & CStr(tc))

        Set eventsToRequest = New Collection
        For i = LBound(eventArray) To UBound(eventArray)
            If Not m_activeSubscriptions.Exists(eventArray(i) & ctxId) Then
                eventsToRequest.Add eventArray(i)
            End If
        Next i

        If eventsToRequest.Count = 0 Then
            If m_debugMode And Not Silent Then Debug.Print "BiDi: Subscription skipped (already active)."
        Else
            ReDim finalArr(eventsToRequest.Count - 1)
            i = 0
            For Each v In eventsToRequest
                finalArr(i) = CStr(v): i = i + 1
            Next v

            Set params = New Dictionary
            params.Add "events", finalArr
            If CStr(tc) <> "" Then
                Set oneCtx = New Collection
                oneCtx.Add CStr(tc)
                params.Add "contexts", oneCtx
            End If

            strRes = ExecuteBiDiCommand("session.subscribe", params, Silent, allowAmbiguousRetry:=False)
            lastRes = strRes

            Dim subscribeJson As Object
            Set subscribeJson = ValidateProtocolResponse(strRes, "session.subscribe")
            subId = RequirePathString( _
                subscribeJson, "result.subscription", ERR_BIDI_PROTOCOL, _
                "BiDi:Protocol:session.subscribe", _
                "Successful session.subscribe response omitted result.subscription.")

            For i = 0 To UBound(finalArr)
                m_activeSubscriptions(finalArr(i) & ctxId) = subId
            Next i
        End If
    Next tc

    ExecuteSessionSubscribe = lastRes

End Function

Private Sub AcquireNavigationResponseStartedSubscription(ByRef ownedSubscriptionId As String)
    Const SUB_KEY As String = "network.responseStarted"
    ownedSubscriptionId = vbNullString

    If m_activeSubscriptions Is Nothing Then Set m_activeSubscriptions = New Dictionary

    ' N1: Borrow an existing global responseStarted subscription without taking ownership of it.
    ' Only a subscription created by this navigation transaction may be removed by its cleanup.
    If m_activeSubscriptions.Exists(SUB_KEY) Then Exit Sub

    Call Me.ExecuteSessionSubscribe(Array(SUB_KEY), Silent:=True)

    If Not m_activeSubscriptions.Exists(SUB_KEY) Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:AcquireNavigationResponseStartedSubscription", _
                  "session.subscribe succeeded but the responseStarted subscription was not " & _
                  "recorded in the local subscription registry."
    End If

    ownedSubscriptionId = CStr(m_activeSubscriptions(SUB_KEY))
    If Len(ownedSubscriptionId) = 0 Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:AcquireNavigationResponseStartedSubscription", _
                  "The responseStarted subscription registry entry has an empty subscription ID."
    End If
End Sub

Private Sub ReleaseNavigationResponseStartedSubscriptionBestEffort( _
    ByVal ownedSubscriptionId As String)

    Const SUB_KEY As String = "network.responseStarted"
    If Len(ownedSubscriptionId) = 0 Then Exit Sub
    If m_activeSubscriptions Is Nothing Then Exit Sub
    If Not m_activeSubscriptions.Exists(SUB_KEY) Then Exit Sub

    ' If registry ownership changed, never unsubscribe a subscription this transaction no longer owns.
    If StrComp(CStr(m_activeSubscriptions(SUB_KEY)), ownedSubscriptionId, vbBinaryCompare) <> 0 Then
        Exit Sub
    End If

    If socket_ Is Nothing Then Exit Sub
    If socket_.state <> StateConnected Then Exit Sub

    On Error GoTo failed

    Dim ids(0 To 0) As String
    ids(0) = ownedSubscriptionId

    Dim params As New Dictionary
    params.Add "subscriptions", ids

    Dim raw As String
    raw = ExecuteBiDiCommand( _
              "session.unsubscribe", _
              params, _
              True, _
              allowAmbiguousRetry:=False, _
              allowRecoveryRetry:=False)

    Call ValidateProtocolResponse(raw, "session.unsubscribe")

    ' Remove the local key only after remote unsubscribe was positively acknowledged.
    If m_activeSubscriptions.Exists(SUB_KEY) Then
        If StrComp(CStr(m_activeSubscriptions(SUB_KEY)), ownedSubscriptionId, vbBinaryCompare) = 0 Then
            m_activeSubscriptions.Remove SUB_KEY
        End If
    End If

    If m_debugMode Then
        Debug.Print "BiDi: Temporary network.responseStarted subscription released."
    End If
    Exit Sub

failed:
    ' Navigation outcome/status remains primary. Keep the registry entry so ClearState can retry
    ' cleanup later instead of pretending the remote subscription is gone.
    If m_debugMode Then
        Debug.Print "BiDi Warning: temporary network.responseStarted unsubscribe was not confirmed. " & _
                    "Err " & CStr(Err.Number) & ": " & Err.description
    End If
    Err.Clear
End Sub

Private Function RecorderRelativeSeconds() As Double
    If socket_ Is Nothing Then Exit Function
    RecorderRelativeSeconds = (socket_.nowMs() / 1000) - m_recorderStartTime
    If RecorderRelativeSeconds < 0# Then RecorderRelativeSeconds = 0#
End Function

Private Sub ResetRecorderRequestHopRunState()
    Set m_recRequestHops = New Dictionary
End Sub

Private Function RecorderRequestHopKey(ByVal requestId As String, ByVal redirectCount As Long) As String
    RecorderRequestHopKey = requestId & "|" & CStr(redirectCount)
End Function

Private Function RecorderRedirectCount(ByVal params As Object) As Long
    Dim redirectText As String
    redirectText = GetPathString(params, "redirectCount")
    If Len(redirectText) > 0 And IsNumeric(redirectText) Then _
        RecorderRedirectCount = CLng(redirectText)
End Function

Private Sub TrackRecorderRequestHopStart(ByVal params As Object, ByVal requestId As String)
    TrackRecorderRequestHopStartCore requestId, RecorderRedirectCount(params)
End Sub

Private Sub TrackRecorderRequestHopStartCore(ByVal requestId As String, ByVal redirectCount As Long)
    If Len(requestId) = 0 Then Exit Sub
    If m_recRequestHops Is Nothing Then Set m_recRequestHops = New Dictionary

    ' Seeing the next redirect hop proves that the prior hop is no longer open even if its
    ' terminal response event was not observed by the recorder.
    If redirectCount > 0 Then
        Dim prevKey As String
        prevKey = RecorderRequestHopKey(requestId, redirectCount - 1)
        If m_recRequestHops.Exists(prevKey) Then
            Dim prevHop As Dictionary
            Set prevHop = m_recRequestHops(prevKey)
            If CBool(prevHop("open")) Then
                prevHop("open") = False
                prevHop("advancedByRedirect") = True
            End If
        End If
    End If

    Dim hopKey As String
    hopKey = RecorderRequestHopKey(requestId, redirectCount)
    If m_recRequestHops.Exists(hopKey) Then Exit Sub

    Dim hop As New Dictionary
    hop.Add "requestId", requestId
    hop.Add "redirectCount", redirectCount
    hop.Add "open", True
    hop.Add "terminalSeen", False
    hop.Add "advancedByRedirect", False
    m_recRequestHops.Add hopKey, hop
End Sub

Private Sub TrackRecorderRequestHopTerminal(ByVal params As Object, ByVal requestId As String)
    TrackRecorderRequestHopTerminalCore requestId, RecorderRedirectCount(params)
End Sub

Private Sub TrackRecorderRequestHopTerminalCore(ByVal requestId As String, ByVal redirectCount As Long)
    If Len(requestId) = 0 Then Exit Sub
    If m_recRequestHops Is Nothing Then Exit Sub

    Dim hopKey As String
    hopKey = RecorderRequestHopKey(requestId, redirectCount)

    Dim hop As Dictionary
    If m_recRequestHops.Exists(hopKey) Then
        Set hop = m_recRequestHops(hopKey)
    Else
        ' Defensive fallback for implementations that omit redirectCount on a terminal event.
        Dim k As Variant
        Dim candidate As Dictionary
        Dim bestRedirect As Long: bestRedirect = -1
        For Each k In m_recRequestHops.keys
            Set candidate = m_recRequestHops(CStr(k))
            If StrComp(CStr(candidate("requestId")), requestId, vbBinaryCompare) = 0 Then
                If CBool(candidate("open")) Then
                    If CLng(candidate("redirectCount")) > bestRedirect Then
                        bestRedirect = CLng(candidate("redirectCount"))
                        Set hop = candidate
                    End If
                End If
            End If
        Next k
        If hop Is Nothing Then Exit Sub
    End If

    hop("terminalSeen") = True
    hop("open") = False
End Sub

Private Sub AppendRecorderUnpairedRequestSummary()
    If m_recRequestHops Is Nothing Then Exit Sub

    Dim total As Long, openAtEnd As Long, other As Long
    Dim k As Variant
    Dim hop As Dictionary

    For Each k In m_recRequestHops.keys
        Set hop = m_recRequestHops(CStr(k))
        If Not CBool(hop("terminalSeen")) Then
            total = total + 1
            If CBool(hop("open")) Then
                openAtEnd = openAtEnd + 1
            Else
                other = other + 1
            End If
        End If
    Next k

    PushTimelineLine "[end] [REQ-UNPAIRED] count=" & CStr(total) & _
                     " | open-at-end=" & CStr(openAtEnd) & _
                     " | other=" & CStr(other)
End Sub

' browsingContext.navigate waits to interactive at the protocol layer. waitMode controls
' only the additional bounded wrapper-side settlement after the command returns. A5 caps command
' correlation ownership independently from the browser-side operation timeout.
Private Function ExecuteBrowsingContextNavigate(ByVal Url As String, _
                                    Optional ByVal waitMode As String = "complete", _
                                    Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                    Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                    Optional ByVal contextId As String = "") As String
    ResetLastSyncState
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    Dim preNavOrigin As String: preNavOrigin = socket_.ExtractOrigin(Url)

    Dim params As New Dictionary
    params.Add "context", targetCtx
    params.Add "url", Url
    params.Add "wait", "interactive"

    ' Explicit child/popup/frame targets must never be retargeted to the main context.
    Dim allowRetarget As Boolean: allowRetarget = (targetCtx = m_mainContextId)

    ' N7: arm only after target resolution and immediately before dispatch. ResolveTargetContext
    ' may drain recorder events, so arming any earlier would let a stale navigationStarted event
    ' cross the per-attempt boundary. No Office yield occurs between this drain/arm and send.
    DrainNonBlockingRecorderQueue
    ArmNavigationSupersessionWatch targetCtx
    NoteFifoPhase "nav-begin"

    Dim strRes As String
    strRes = ExecuteBiDiCommand("browsingContext.navigate", params, _
                                allowAmbiguousRetry:=False, _
                                allowContextRetarget:=allowRetarget, _
                                commandTimeoutMs:=ResolveNavigationTransportTimeout(maxTimeoutMs))
    NoteFifoPhase "nav-end"
    Dim navJson As Object
    Set navJson = ValidateProtocolResponse(strRes, "browsingContext.navigate")

    ' Bind A6 HTTP-status capture before any settlement wait drains buffered network events.
    ' The navigation id is the correlation key defined by WebDriver BiDi network events.
    BindNavigationHttpCapture targetCtx, _
                              GetPathString(navJson, "result.navigation"), _
                              GetPathString(navJson, "result.url")

    Dim postNavOrigin As String
    postNavOrigin = socket_.ExtractOrigin(GetPathString(navJson, "result.url"))
    If Len(preNavOrigin) > 0 And Len(postNavOrigin) > 0 Then
        If LCase$(preNavOrigin) <> LCase$(postNavOrigin) Then
            m_cdpSessionId = ""
            If m_debugMode Then
                Debug.Print "BiDi: CDP session invalidated (cross-origin: " & _
                            preNavOrigin & " -> " & postNavOrigin & ")"
            End If
        End If
    End If

    If LCase$(waitMode) = "complete" Then
        m_fifoPhaseSettleMarked = True
        SettleAfterNavigation targetCtx, minStableMs, maxTimeoutMs
    End If
    ExecuteBrowsingContextNavigate = strRes
End Function

Private Sub ResetNavigationHttpCaptureState()
    m_navHttpCaptureArmed = False
    m_navHttpCaptureOwnerContextId = vbNullString
    m_navHttpCaptureExpectedNavigationId = vbNullString
    m_navHttpCaptureExpectedUrl = vbNullString
    m_navHttpCaptureStatusKnown = False
    m_navHttpCaptureStatus = 0
    m_navHttpCaptureStatusText = vbNullString
    m_navHttpCaptureResponseUrl = vbNullString
    m_navHttpCaptureRedirectCount = 0
    m_navHttpCaptureLossBaseline = 0
End Sub

Private Sub ArmNavigationHttpCapture(ByVal contextId As String)
    ResetNavigationHttpCaptureState
    m_navHttpCaptureOwnerContextId = contextId
    m_navHttpCaptureLossBaseline = CurrentTotalAsyncEventLossCount()
    m_navHttpCaptureArmed = True
End Sub

Private Sub BindNavigationHttpCapture(ByVal contextId As String, _
                                      ByVal navigationId As String, _
                                      ByVal resultUrl As String)
    If Not m_navHttpCaptureArmed Then Exit Sub
    If StrComp(contextId, m_navHttpCaptureOwnerContextId, vbBinaryCompare) <> 0 Then Exit Sub

    ' A client-side/meta navigation that supersedes the command has a different navigation id.
    ' Never carry a status captured for the earlier document into the successor transaction.
    If Len(navigationId) > 0 And _
       StrComp(navigationId, m_navHttpCaptureExpectedNavigationId, vbBinaryCompare) <> 0 Then
        m_navHttpCaptureStatusKnown = False
        m_navHttpCaptureStatus = 0
        m_navHttpCaptureStatusText = vbNullString
        m_navHttpCaptureResponseUrl = vbNullString
        m_navHttpCaptureRedirectCount = 0
    End If

    m_navHttpCaptureExpectedNavigationId = navigationId
    m_navHttpCaptureExpectedUrl = resultUrl
End Sub

Private Sub ResetNavigationSupersessionWatch()
    m_navSupersessionWatchArmed = False
    m_navSupersessionOwnerContextId = vbNullString
    m_navSupersessionObservedCount = 0
    m_navSupersessionNavigationId = vbNullString
    m_navSupersessionUrl = vbNullString
End Sub

Private Sub ArmNavigationSupersessionWatch(ByVal contextId As String)
    ResetNavigationSupersessionWatch
    m_navSupersessionOwnerContextId = contextId
    m_navSupersessionWatchArmed = True
End Sub

Private Sub ObserveNavigationStartedForActiveNavigate(ByVal json As Object)
    Dim eventCtx As String
    eventCtx = GetPathString(json, "params.context")
    If Len(eventCtx) = 0 Then Exit Sub

    Dim navigationId As String
    Dim navigationUrl As String
    navigationId = GetPathString(json, "params.navigation")
    navigationUrl = GetPathString(json, "params.url")

    If m_navSupersessionWatchArmed Then
        If StrComp(eventCtx, m_navSupersessionOwnerContextId, vbBinaryCompare) = 0 Then
            If m_navSupersessionObservedCount < 2147483647 Then _
                m_navSupersessionObservedCount = m_navSupersessionObservedCount + 1
            m_navSupersessionNavigationId = navigationId
            m_navSupersessionUrl = navigationUrl
        End If
    End If

    ' Bind from navigationStarted as well as the command result. This is essential when Chromium
    ' returns an error for the command because a later page-driven navigation superseded it.
    If m_navHttpCaptureArmed Then
        If StrComp(eventCtx, m_navHttpCaptureOwnerContextId, vbBinaryCompare) = 0 And _
           Len(navigationId) > 0 Then
            BindNavigationHttpCapture eventCtx, navigationId, navigationUrl
        End If
    End If
End Sub

Private Function IsConcurrentNavigationSupersession(ByVal errNum As Long, _
                                                    ByVal errSrc As String, _
                                                    ByVal errDesc As String) As Boolean
    If errNum <> ERR_BIDI_PROTOCOL Then Exit Function
    If InStr(1, errSrc, "browsingContext.navigate", vbTextCompare) = 0 Then Exit Function

    Dim d As String
    d = LCase$(errDesc)
    IsConcurrentNavigationSupersession = _
        (InStr(d, "navigation canceled by concurrent navigation") > 0 Or _
         InStr(d, "navigation cancelled by concurrent navigation") > 0)
End Function

Private Function TryAdoptConcurrentNavigation(ByVal targetCtx As String, _
                                              ByVal requestedUrl As String, _
                                              ByVal waitNetworkIdle As Boolean, _
                                              ByVal minStableMs As Long, _
                                              ByVal maxTimeoutMs As Long) As Boolean
    Const ADOPTION_EVENT_WAIT_MS As Long = 2000

    Dim startedAt As Currency
    startedAt = socket_.NowTicks()

    Do
        ' Non-blocking drain may pump the socket but never Office/VBA messages. Event dispatch
        ' updates the per-attempt watch and, when armed, the HTTP-status navigation binding.
        DrainNonBlockingRecorderQueue

        If m_navSupersessionWatchArmed And _
           StrComp(m_navSupersessionOwnerContextId, targetCtx, vbBinaryCompare) = 0 Then
            ' Two navigationStarted events prove that the command navigation was superseded.
            ' One event is also sufficient when its URL is visibly different from targetUrl; this
            ' covers implementations that do not surface the canceled first navigation event.
            If m_navSupersessionObservedCount >= 2 Or _
               (m_navSupersessionObservedCount >= 1 And Len(m_navSupersessionUrl) > 0 And _
                StrComp(Trim$(m_navSupersessionUrl), Trim$(requestedUrl), vbBinaryCompare) <> 0) Then
                If m_debugMode Then
                    Debug.Print "BiDi: Adopted concurrent successor navigation. id=" & _
                                m_navSupersessionNavigationId & " | url=" & m_navSupersessionUrl
                End If

                If waitNetworkIdle Then
                    SettleAfterNavigation targetCtx, minStableMs, maxTimeoutMs
                End If

                ' Settlement may have drained the final responseStarted event. Drain once more
                ' for waitNetworkIdle=False and for responses arriving at the settlement tail.
                DrainNonBlockingRecorderQueue
                TryAdoptConcurrentNavigation = True
                Exit Function
            End If
        End If

        If socket_.elapsedMs(startedAt) >= ADOPTION_EVENT_WAIT_MS Then Exit Do
        socket_.YieldExecution 10, False
    Loop
End Function

Private Function NavigationHttpCaptureLossSinceArm() As Long
    If Not m_navHttpCaptureArmed Then Exit Function

    Dim delta As Long
    delta = CurrentTotalAsyncEventLossCount() - m_navHttpCaptureLossBaseline
    If delta < 0 Then delta = 0
    NavigationHttpCaptureLossSinceArm = delta
End Function

Private Function IsHttpNavigationUrl(ByVal Value As String) As Boolean
    Dim normalized As String
    normalized = LCase$(Trim$(Value))

    IsHttpNavigationUrl = _
        (Left$(normalized, 7) = "http://" Or Left$(normalized, 8) = "https://")
End Function

Private Sub HandleNavigationResponseStartedEvent(ByVal json As Object)
    If Not m_navHttpCaptureArmed Then Exit Sub
    If Len(m_navHttpCaptureExpectedNavigationId) = 0 Then Exit Sub

    ' Chromium may emit network.responseStarted with a synthetic status (commonly 200) for
    ' non-HTTP main documents such as data:, about:, file:, or blob:. ExecuteNavigateAndGetStatus
    ' promises an HTTP status, so a non-HTTP final navigation can never satisfy this capture.
    If Not IsHttpNavigationUrl(m_navHttpCaptureExpectedUrl) Then Exit Sub

    Dim eventCtx As String
    eventCtx = GetPathString(json, "params.context")
    If StrComp(eventCtx, m_navHttpCaptureOwnerContextId, vbBinaryCompare) <> 0 Then Exit Sub

    Dim navigationId As String
    navigationId = GetPathString(json, "params.navigation")
    If StrComp(navigationId, m_navHttpCaptureExpectedNavigationId, vbBinaryCompare) <> 0 Then Exit Sub

    Dim responseObj As Object
    Set responseObj = GetPathObject(json, "params.response")
    If responseObj Is Nothing Then Exit Sub

    Dim responseUrl As String
    Call TryGetScalarTextField(responseObj, "url", responseUrl)

    ' The network event itself must also identify an HTTP(S) response. This prevents a synthetic
    ' response.status attached to a non-HTTP scheme from being exposed as an HTTP status code.
    If Not IsHttpNavigationUrl(responseUrl) Then Exit Sub

    If Not responseObj.Exists("status") Then Exit Sub
    If IsObject(responseObj("status")) Or IsNull(responseObj("status")) Then Exit Sub
    If Not IsNumeric(responseObj("status")) Then Exit Sub

    Dim redirectCount As Long
    Dim redirectText As String
    redirectText = GetPathString(json, "params.redirectCount")
    If IsNumeric(redirectText) Then redirectCount = CLng(redirectText)

    ' A redirect chain reuses the same navigation id. Keep the greatest redirectCount, i.e. the
    ' latest main-document response in that navigation transaction.
    If m_navHttpCaptureStatusKnown Then
        If redirectCount < m_navHttpCaptureRedirectCount Then Exit Sub
    End If

    m_navHttpCaptureStatusKnown = True
    m_navHttpCaptureStatus = CLng(responseObj("status"))
    m_navHttpCaptureRedirectCount = redirectCount

    Call TryGetScalarTextField(responseObj, "statusText", m_navHttpCaptureStatusText)

    m_navHttpCaptureResponseUrl = responseUrl
End Sub

Private Sub SettleAfterNavigation(ByVal contextId As String, _
                                  ByVal minStableMs As Long, _
                                  ByVal maxTimeoutMs As Long)
    m_lastSyncAttempted = True
    ' A settle reached without ExecuteBrowsingContextNavigate (adopted concurrent navigation)
    ' marks its own start; after navigate, nav-end already marks it.
    If Not m_fifoPhaseSettleMarked Then NoteFifoPhase "settle-begin"
    m_fifoPhaseSettleMarked = False
    On Error GoTo failed

    Dim urlStable As Boolean
    urlStable = WaitForUrlStability(contextId, 1000, maxTimeoutMs)
    NoteFifoPhase "url-stable-end"
    If StrComp(contextId, m_mainContextId, vbBinaryCompare) = 0 Then
        UpdateMainContextId True, True
    End If
    WaitForNetworkIdleSpa minStableMs, maxTimeoutMs, contextId
    NoteFifoPhase "spa-end"

    m_lastSyncSucceeded = urlStable
    If Not urlStable Then
        RecordSyncFailure 504, "LogicalTimeout", _
            "URL and readyState did not remain stable within " & maxTimeoutMs & "ms."
        If m_debugMode Then Debug.Print "BiDi: navigate URL-stability timeout (best-effort)."
    End If
    Exit Sub

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    RecordSyncFailure errorNumber, errorSource, errorDescription
    On Error GoTo 0
    NoteFifoPhase "settle-error"

    If errorNumber = ERR_CONSENSUS_HALT Then
        Err.Raise errorNumber, errorSource, errorDescription
    End If
    If m_debugMode Then Debug.Print "BiDi: navigate settle best-effort skip: " & errorDescription
End Sub

Private Function ExecuteBulkInputWithKeyFallback(ByVal targetCtx As String, _
                                                   ByVal args As Collection, _
                                                   ByVal waitNetworkIdle As Boolean, _
                                                   ByVal minStableMs As Long, _
                                                   ByVal maxTimeoutMs As Long, _
                                                   ByVal locatorKind As ElementLocatorKind, _
                                                   ByVal locator As Variant, _
                                                   ByVal searchTimeoutMs As Long, _
                                                   ByVal callerName As String) As String
    On Error GoTo BulkFailed

    ExecuteBulkInputWithKeyFallback = ExecuteBaseAction( _
        targetCtx, "input", args, waitNetworkIdle, minStableMs, True, _
        DEFAULT_STALE_RETRIES, maxTimeoutMs, False, locatorKind, locator, _
        searchTimeoutMs, callerName)

    If m_debugMode Then
        Debug.Print "BiDi: Action 'input' completed after activeElement stabilization."
    End If
    Exit Function

BulkFailed:
    Dim bulkErrNumber As Long
    Dim bulkErrSource As String
    Dim bulkErrDescription As String

    bulkErrNumber = Err.Number
    bulkErrSource = Err.source
    bulkErrDescription = Err.description

    ' Leave the active error handler before deciding whether fallback is safe.
    ' This also makes the FallbackFailed handler below effective.
    Resume BulkFallback

BulkFallback:
    ' Resume re-enables the procedure's original handler; disable it before
    ' re-raising any non-replayable failure to the caller.
    On Error GoTo 0

    If bulkErrNumber = ERR_CONSENSUS_HALT Or _
       bulkErrNumber = ERR_SESSION_CONTINUITY_LOST Or _
       IsAmbiguousDispatchFailure(bulkErrNumber, bulkErrSource, bulkErrDescription) Or _
       Left$(bulkErrDescription, 18) = "INPUT_NOT_EDITABLE" Or _
       Left$(bulkErrDescription, 20) = "INPUT_VALUE_REJECTED" Then
        Err.Raise bulkErrNumber, bulkErrSource, bulkErrDescription
    End If

    On Error Resume Next
    LogActionDiagnosticLine "[INPUT-BULK-FALLBACK] reason=" & _
                            Replace(bulkErrDescription, vbCrLf, " ")
    Err.Clear
    On Error GoTo FallbackFailed

    Dim keySafetyMs As Long
    keySafetyMs = maxTimeoutMs
    If keySafetyMs < 20000 Then keySafetyMs = 20000

    Dim keyResult As String
    keyResult = ExecuteBaseAction( _
        targetCtx, "input_keys", args, False, minStableMs, False, _
        DEFAULT_STALE_RETRIES, keySafetyMs, False, locatorKind, locator, _
        searchTimeoutMs, callerName & ":bulk-fallback")

    Call TrySyncPhase(targetCtx, waitNetworkIdle, _
                      SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS), _
                      SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS), False)

    ExecuteBulkInputWithKeyFallback = keyResult
    If m_debugMode Then
        Debug.Print "BiDi: Action 'input_keys' completed as bulk-input fallback."
    End If
    Exit Function

FallbackFailed:
    Dim fallbackErrNumber As Long
    Dim fallbackErrSource As String
    Dim fallbackErrDescription As String

    fallbackErrNumber = Err.Number
    fallbackErrSource = Err.source
    fallbackErrDescription = Err.description

    Err.Raise fallbackErrNumber, fallbackErrSource, _
              fallbackErrDescription & " | bulk-input failure: " & bulkErrDescription
End Function

Private Function ExecuteInputValueCore(ByVal locatorKind As ElementLocatorKind, _
                                       ByVal locator As Variant, _
                                       ByVal valueToSet As String, _
                                       ByVal searchTimeoutMs As Long, _
                                       ByVal waitNetworkIdle As Boolean, _
                                       ByVal minStableMs As Long, _
                                       ByVal maxTimeoutMs As Long, _
                                       ByVal contextId As String, _
                                       ByVal useKeyEvents As Boolean, _
                                       ByVal UseNativeKeys As Boolean, _
                                       ByVal callerName As String, _
                                       Optional ByVal selectAllFirst As Boolean = False) As String
    ResetLastSyncState
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    Dim sharedId As String
    sharedId = ResolveElementSharedId( _
        locatorKind, locator, targetCtx, searchTimeoutMs, callerName, _
        preferVisible:=PrefersVisibleTarget("input"))

    Dim args As Collection: Set args = NewElementArgs(sharedId, valueToSet)
    If UseNativeKeys Then
        Dim nativeKeyActions As Collection
        Set nativeKeyActions = BuildNativeKeyActions(valueToSet, callerName, selectAllFirst)

        ' Synthetic focus click: a pointer click would place the caret at the click point,
        ' so native keys would land mid-text instead of at the end as in v6.5.
        Dim focusArgs As Collection: Set focusArgs = NewElementArgs(sharedId)
        Call ExecuteBaseAction(targetCtx, "focus_click", focusArgs, False, minStableMs, _
                               True, DEFAULT_STALE_RETRIES, maxTimeoutMs, False, _
                               locatorKind, locator, searchTimeoutMs, callerName)
        ExecuteInputValueCore = PerformNativeKeyInput( _
            targetCtx, nativeKeyActions, maxTimeoutMs, waitNetworkIdle, minStableMs)
        If m_debugMode Then Debug.Print "BiDi: Action 'native_keys' completed."
    ElseIf Not useKeyEvents Then
        ExecuteInputValueCore = ExecuteBulkInputWithKeyFallback( _
            targetCtx, args, waitNetworkIdle, minStableMs, maxTimeoutMs, _
            locatorKind, locator, searchTimeoutMs, callerName)
    Else
        Dim keySafetyMs As Long: keySafetyMs = maxTimeoutMs
        If keySafetyMs < 20000 Then keySafetyMs = 20000

        Dim keyResult As String
        keyResult = ExecuteBaseAction( _
            targetCtx, "input_keys", args, False, minStableMs, False, _
            DEFAULT_STALE_RETRIES, keySafetyMs, False, locatorKind, locator, _
            searchTimeoutMs, callerName)

        Call TrySyncPhase(targetCtx, waitNetworkIdle, _
                          SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS), _
                          SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS), False)
        ExecuteInputValueCore = keyResult
        If m_debugMode Then Debug.Print "BiDi: Action 'input_keys' completed."
    End If
End Function

Public Function ExecuteClick(ByVal xpath As Variant, _
                             Optional ByVal searchTimeoutMs As Long = 10000, _
                             Optional ByVal waitNetworkIdle As Boolean = True, _
                             Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                             Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                             Optional ByVal contextId As String = "", _
                             Optional ByVal checkUrl As Boolean = False, _
                             Optional ByVal searchShadow As Boolean = False, _
                             Optional ByVal requireUnlocker As Boolean = False) As String
    Const METHOD_NAME As String = "ExecuteClick"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    Dim noValue As Variant
    ExecuteClick = CStr(ExecuteElementActionCore( _
        kind, xpath, ElementActionClick, False, noValue, _
        searchTimeoutMs, True, waitNetworkIdle, minStableMs, maxTimeoutMs, _
        checkUrl, contextId, METHOD_NAME, True))
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

Public Function ExecuteInputValue(ByVal xpath As Variant, _
                                  ByVal valueToSet As String, _
                                  Optional ByVal searchTimeoutMs As Long = 10000, _
                                  Optional ByVal waitNetworkIdle As Boolean = True, _
                                  Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                  Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                  Optional ByVal contextId As String = "", _
                                  Optional ByVal useKeyEvents As Boolean = True, _
                                  Optional ByVal UseNativeKeys As Variant, _
                                  Optional ByVal selectAllFirst As Boolean = False, _
                                  Optional ByVal searchShadow As Boolean = False, _
                                  Optional ByVal requireUnlocker As Boolean = False) As String
    Const METHOD_NAME As String = "ExecuteInputValue"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    ' useNativeKeys has no default so an omitted argument is detectable (IsMissing).
    ' Explicit argument > explicit useKeyEvents:=False (direct write) > UseNativeKeys property.
    Dim effectiveNativeKeys As Boolean
    If Not IsMissing(UseNativeKeys) Then
        effectiveNativeKeys = CBool(UseNativeKeys)
    ElseIf Not useKeyEvents Then
        effectiveNativeKeys = False
    Else
        effectiveNativeKeys = m_useNativeKeys
    End If

    ExecuteInputValue = ExecuteInputValueCore( _
        kind, xpath, valueToSet, searchTimeoutMs, waitNetworkIdle, _
        minStableMs, maxTimeoutMs, contextId, useKeyEvents, effectiveNativeKeys, _
        METHOD_NAME, selectAllFirst)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

Public Function ExecuteSetFiles(ByVal xpath As Variant, _
                                ByVal filePaths As Variant, _
                                Optional ByVal searchTimeoutMs As Long = 10000, _
                                Optional ByVal waitNetworkIdle As Boolean = True, _
                                Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                Optional ByVal contextId As String = "", _
                                Optional ByVal searchShadow As Boolean = False, _
                                Optional ByVal requireUnlocker As Boolean = False) As String
    Const METHOD_NAME As String = "ExecuteSetFiles"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    ExecuteSetFiles = ExecuteSetFilesCore( _
        kind, xpath, filePaths, searchTimeoutMs, waitNetworkIdle, _
        minStableMs, maxTimeoutMs, contextId, METHOD_NAME)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

' Shares input.setFiles across locator types.
Private Function ExecuteSetFilesCore(ByVal locatorKind As ElementLocatorKind, _
                                     ByVal locator As Variant, _
                                     ByVal filePaths As Variant, _
                                     ByVal searchTimeoutMs As Long, _
                                     ByVal waitNetworkIdle As Boolean, _
                                     ByVal minStableMs As Long, _
                                     ByVal maxTimeoutMs As Long, _
                                     ByVal contextId As String, _
                                     ByVal callerName As String) As String
    ResetLastSyncState

    Dim targetCtx As String
    targetCtx = ResolveTargetContext(contextId)

    Dim sharedId As String
    sharedId = ResolveElementSharedId( _
        locatorKind, locator, targetCtx, searchTimeoutMs, callerName)

    Dim paths As Variant
    paths = NormalizeFilePaths(filePaths)

    ' Validate ownership before input.setFiles changes browser state.
    If waitNetworkIdle Then
        ValidateSignalWaitContext targetCtx, callerName
    End If

    ExecuteSetFilesCore = PerformSetFiles( _
        targetCtx, sharedId, paths, maxTimeoutMs, waitNetworkIdle, minStableMs)

    If m_debugMode Then Debug.Print "BiDi: Action 'set_files' completed."
End Function

' Short-lived input[type=file] path.
'
' PUBLIC CONTRACT
' ---------------
' Name: ExecuteSetFileSelectionViaDialog
'
' "FileSelection" is intentional terminology. input.setFiles changes the selection state of
' an HTML file input; it does not itself mean that an application upload has completed.
' The caller SHOULD arm ArmNetworkSignal, ArmContentSignal, and/or ArmVisibilitySignal first;
' the selected signal(s) describe the application-level completion condition after setFiles.
'
' Arming is deliberately NOT enforced. Without an armed signal the final wait falls back to
' idle-only consensus, which cannot distinguish "the application finished" from "the application
' ignored the change" -- both are quiet. That weakness is reported rather than pre-empted:
' [SPA-WAIT-BEGIN]/[SPA-WAIT-END] simply omit the signal= field for an ungated wait, and the
' [SPA-ACT] burst recorded after setFiles lists the mutation paths this site actually produces.
' An unarmed run is therefore the discovery run: it completes, and its log yields the xpath to
' arm next time (DOM: -> ArmContentSignal, ATTR:..[style] -> ArmVisibilitySignal). Refusing to
' run would withhold exactly the evidence the caller needs to write the signal.
'
' Native picker suppression is Chromium-specific and deliberately narrow:
'   CDP Page.setInterceptFileChooserDialog(enabled=True, cancel=False)
' The CDP session is resolved from the SAME BiDi browsing context as the trigger locator and is
' held for cleanup so iframe/popup contexts do not silently fall back to the main-context session.
'
' File-dialog observation and file selection remain WebDriver BiDi:
'   input.fileDialogOpened -> event.element.sharedId -> input.setFiles
'
' The trigger always uses a trusted BiDi pointer action; UseTrustedClick does not change this
' composite operation. No SPA wait occurs after the trigger click. Final synchronization starts
' only after input.setFiles succeeds and after the native-picker interceptor is released.
'
' RETRY CONTRACT
' --------------
' The trigger click and input.setFiles are state-changing and are never replayed internally after
' an ambiguous outcome. If the final completion wait fails after input.setFiles succeeds, the
' raised error is prefixed PostSelectionCompletionFailed and explicitly warns that selection may
' already have started application work; callers must not blindly retry the whole operation.
Public Function ExecuteSetFileSelectionViaDialog(ByVal triggerXPath As Variant, _
                                                 ByVal filePaths As Variant, _
                                                 Optional ByVal searchTimeoutMs As Long = 10000, _
                                                 Optional ByVal fileDialogTimeoutMs As Long = 10000, _
                                                 Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                                 Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                                 Optional ByVal contextId As String = "", _
                                                 Optional ByVal searchShadow As Boolean = False, _
                                                 Optional ByVal requireUnlocker As Boolean = False) As String
    Const METHOD_NAME As String = "ExecuteSetFileSelectionViaDialog"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, triggerXPath)

    ExecuteSetFileSelectionViaDialog = ExecuteSetFileSelectionViaDialogCore( _
        kind, triggerXPath, filePaths, searchTimeoutMs, fileDialogTimeoutMs, _
        minStableMs, maxTimeoutMs, contextId, METHOD_NAME)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

' Runs the native file-chooser transaction for XPath trigger locators.
Private Function ExecuteSetFileSelectionViaDialogCore(ByVal triggerLocatorKind As ElementLocatorKind, _
                                                       ByVal triggerLocator As Variant, _
                                                       ByVal filePaths As Variant, _
                                                       ByVal searchTimeoutMs As Long, _
                                                       ByVal fileDialogTimeoutMs As Long, _
                                                       ByVal minStableMs As Long, _
                                                       ByVal maxTimeoutMs As Long, _
                                                       ByVal contextId As String, _
                                                       ByVal callerName As String) As String
    Dim methodName As String
    methodName = callerName

    ' Acquire before any chooser/capture state mutation.
    Dim exclusiveCaptureEntered As Boolean
    EnterExclusiveCaptureOperation methodName
    exclusiveCaptureEntered = True

    Dim captureGeneration As Long
    captureGeneration = m_exclusiveCaptureGeneration

    On Error GoTo failed

    ResetLastSyncState

    Dim targetCtx As String
    targetCtx = ResolveTargetContext(contextId)
    RequireCurrentCaptureGeneration captureGeneration, methodName

    Dim signalsAdopted As Boolean

    If AnySignalArmed() Then
        If Len(m_signalOwnerContextId) = 0 Or _
           StrComp(targetCtx, m_signalOwnerContextId, vbBinaryCompare) <> 0 Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                      "CompletionSignalContextMismatch: The active completion signal does not belong " & _
                      "to the file-selection context." & vbCrLf & _
                      "Signal owner: " & m_signalOwnerContextId & vbCrLf & _
                      "Target: " & targetCtx
        End If
    End If

    ' Any active completion signals have now been validated as belonging to
    ' this file-selection operation. From this point, failure cleanup may
    ' consume them; failures before this point must leave unrelated arms intact.
    signalsAdopted = True

    If m_fileChooserInterceptMayBeActive Then
        If Not ReleaseTrackedFileChooserInterceptionBestEffort(True) Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                      "ResidualFileChooserInterception: a previous native file-chooser " & _
                      "interception could not be confirmed disabled. Call Shutdown or " & _
                      "reconnect before starting another file-selection operation."
        End If
        RequireCurrentCaptureGeneration captureGeneration, methodName
    End If

    Dim paths As Variant
    paths = NormalizeFilePaths(filePaths)

    Dim pathCount As Long
    pathCount = VariantArrayCount(paths)
    If pathCount = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "NoFilesSupplied: No file paths were supplied for file selection."
    End If

    Dim vDialogTimeout As Long
    Dim vMinStable As Long
    Dim vMaxTimeout As Long
    vDialogTimeout = SanitizeMs(fileDialogTimeoutMs, "fileDialogTimeoutMs", 10000)
    vMinStable = SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS)
    vMaxTimeout = SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS)

    Me.ExecuteSessionSubscribe Array("input.fileDialogOpened"), , True
    RequireCurrentCaptureGeneration captureGeneration, methodName

    ' Resolve before arming so locator work cannot consume an unrelated chooser event.
    Dim triggerSharedId As String
    triggerSharedId = ResolveElementSharedId( _
        triggerLocatorKind, triggerLocator, targetCtx, searchTimeoutMs, callerName, _
        preferVisible:=PrefersVisibleTarget("click"))
    RequireCurrentCaptureGeneration captureGeneration, methodName

    Dim fileChooserCdpSessionId As String
    fileChooserCdpSessionId = GetCdpSessionIdForContext(targetCtx)
    RequireCurrentCaptureGeneration captureGeneration, methodName
    BeginNativeFileChooserInterception targetCtx, fileChooserCdpSessionId
    RequireCurrentCaptureGeneration captureGeneration, methodName, _
        "Native file-chooser interception may already be active; do not blindly retry the operation."

    ProcessRecorderQueue
    RequireCurrentCaptureGeneration captureGeneration, methodName
    ArmFileDialogCapture targetCtx
    RequireCurrentCaptureGeneration captureGeneration, methodName

    Dim clickArgs As Collection
    Set clickArgs = NewElementArgs(triggerSharedId)

    ' The chooser trigger requires real user activation.
    Dim clickResult As String
    RequireCurrentCaptureGeneration captureGeneration, methodName
    clickResult = PerformTrustedClick(targetCtx, clickArgs, vMaxTimeout, False)
    RequireCurrentCaptureGeneration captureGeneration, methodName, _
        "The chooser trigger may already have been dispatched; do not blindly retry the operation."

    If Not WaitForFileDialogCapture(vDialogTimeout, captureGeneration, methodName) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "FileDialogTimeout: input.fileDialogOpened was not observed within " & _
                  vDialogTimeout & "ms."
    End If

    If Not m_fileDlgMultipleKnown Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:" & callerName, _
                  "FileDialogMissingMultiple: input.fileDialogOpened did not include the " & _
                  "required 'multiple' field."
    End If

    If Not m_fileDlgHasElement Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "FileDialogHasNoInputElement: input.fileDialogOpened had no HTML " & _
                  "file-input element. Elementless picker paths are outside this API contract."
    End If

    If pathCount > 1 And Not m_fileDlgMultiple Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "MultipleFilesNotAllowed: the opened file input does not allow multiple files."
    End If

    Dim capturedSharedId As String
    capturedSharedId = m_fileDlgSharedId

    Dim setFilesResult As String
    RequireCurrentCaptureGeneration captureGeneration, methodName, _
        "The chooser trigger may already have been dispatched; do not blindly retry the operation."
    setFilesResult = PerformSetFiles(targetCtx, capturedSharedId, paths, _
                                     vMaxTimeout, False, vMinStable)

    Dim selectionApplied As Boolean
    selectionApplied = True

    RequireCurrentCaptureGeneration captureGeneration, methodName, _
        "input.setFiles may already have been applied; do not blindly retry the operation."
    ResetFileDialogCaptureState

    If Not ReleaseTrackedFileChooserInterceptionBestEffort(True) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "PostSelectionInterceptionCleanupFailed: input.setFiles succeeded, but native " & _
                  "file-chooser interception could not be confirmed disabled. The selection may " & _
                  "already have triggered application work; do not retry the whole operation. " & _
                  "Call Shutdown or reconnect before further file-chooser use."
    End If

    RunRequiredSpaSync targetCtx, vMinStable, vMaxTimeout
    ExecuteSetFileSelectionViaDialogCore = setFilesResult

    LeaveExclusiveCaptureOperation methodName
    exclusiveCaptureEntered = False

    If m_debugMode Then Debug.Print "BiDi: Action 'set_file_selection_via_dialog' completed."
    Exit Function

failed:
    Dim primaryErrNum As Long
    Dim primaryErrSrc As String
    Dim primaryErrDesc As String
    primaryErrNum = Err.Number
    primaryErrSrc = Err.source
    primaryErrDesc = Err.description

    Dim cleanupConfirmed As Boolean
    Resume FileDialogFailureCleanup

FileDialogFailureCleanup:
    On Error Resume Next
    ResetFileDialogCaptureState
    cleanupConfirmed = ReleaseTrackedFileChooserInterceptionBestEffort(True)
    If signalsAdopted And AnySignalArmed() Then Me.DisarmSignal
    If exclusiveCaptureEntered Then LeaveExclusiveCaptureOperation methodName
    On Error GoTo 0

    If primaryErrNum = 0 Then primaryErrNum = ERR_ACTION_FAILED

    If selectionApplied And InStr(1, primaryErrDesc, "PostSelectionInterceptionCleanupFailed:", vbBinaryCompare) = 0 Then
        Dim underlyingSrc As String
        underlyingSrc = primaryErrSrc
        If Len(underlyingSrc) = 0 Then underlyingSrc = "(unknown)"

        primaryErrSrc = "BiDi:" & callerName
        primaryErrDesc = _
            "PostSelectionCompletionFailed: input.setFiles succeeded before the completion " & _
            "wait failed. File selection may already have triggered application work; do not " & _
            "blindly retry the whole file-selection operation." & vbCrLf & _
            "Underlying source: " & underlyingSrc & vbCrLf & _
            "Underlying error: " & primaryErrDesc
    ElseIf Len(primaryErrSrc) = 0 Then
        primaryErrSrc = "BiDi:" & callerName
    End If

    If m_fileChooserInterceptMayBeActive And Not cleanupConfirmed Then
        primaryErrDesc = primaryErrDesc & vbCrLf & _
            "InterceptionCleanupPending: native file-chooser interception may still be active. " & _
            "Call Shutdown or reconnect before further file-chooser use."
    End If

    Err.Raise primaryErrNum, primaryErrSrc, primaryErrDesc
End Function

Private Function NormalizeFilePaths(ByVal Value As Variant) As Variant
    Dim source As Variant
    If IsArray(Value) Then
        source = Value
    Else
        source = Split(Replace(CStr(Value), vbCrLf, vbLf), vbLf)
    End If

    Dim srcLb As Long
    Dim srcUb As Long
    If Not TryGetVariantArrayBounds(source, srcLb, srcUb) Then
        NormalizeFilePaths = Array()
        Exit Function
    End If

    Dim out() As String, Count As Long, i As Long
    ReDim out(0 To srcUb - srcLb)
    For i = srcLb To srcUb
        Dim Item As String: Item = Trim$(CStr(source(i)))
        If Len(Item) > 0 Then out(Count) = Item: Count = Count + 1
    Next i

    If Count = 0 Then
        NormalizeFilePaths = Array()
    Else
        ReDim Preserve out(0 To Count - 1)
        NormalizeFilePaths = out
    End If
End Function

Private Function TryGetVariantArrayBounds(ByVal values As Variant, _
                                          ByRef lb As Long, _
                                          ByRef ub As Long) As Boolean
    If Not IsArray(values) Then Exit Function

    On Error GoTo NoBounds
    lb = LBound(values)
    ub = UBound(values)
    TryGetVariantArrayBounds = (ub >= lb)
    Exit Function

NoBounds:
    Err.Clear
End Function

Private Function VariantArrayCount(ByVal values As Variant) As Long
    Dim lb As Long
    Dim ub As Long
    If TryGetVariantArrayBounds(values, lb, ub) Then
        VariantArrayCount = ub - lb + 1
    End If
End Function

Private Sub ArmFileDialogCapture(ByVal contextId As String)
    ResetFileDialogCaptureState
    m_fileDlgOwnerContextId = contextId
    m_fileDlgDroppedEventsAtArm = CurrentFileDialogRelevantLossCount()
    m_fileDlgArmed = True
    LogSignalLine "[FILE-DIALOG-ARM] ctx=" & contextId & _
                  " | droppedBase=" & CStr(m_fileDlgDroppedEventsAtArm)
End Sub

Private Function FileDialogDroppedEventsSinceArm() As Long
    Dim delta As Long
    delta = CurrentFileDialogRelevantLossCount() - m_fileDlgDroppedEventsAtArm
    If delta < 0 Then delta = 0
    FileDialogDroppedEventsSinceArm = delta
End Function

Private Function WaitForFileDialogCapture(ByVal timeoutMs As Long, _
                                          ByVal captureGeneration As Long, _
                                          ByVal methodName As String) As Boolean
    Dim startTick As Currency
    startTick = socket_.NowTicks()

    Do
        ProcessRecorderQueue
        RequireCurrentCaptureGeneration captureGeneration, methodName, _
            "The chooser trigger may already have been dispatched; do not blindly retry the operation."

        Dim droppedSinceArm As Long
        droppedSinceArm = FileDialogDroppedEventsSinceArm()
        If droppedSinceArm > 0 Then
            LogSignalLine "[FILE-DIALOG-LOSS] ctx=" & m_fileDlgOwnerContextId & _
                          " | droppedSinceArm=" & CStr(droppedSinceArm)
            m_fileDlgArmed = False
            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:ExecuteSetFileSelectionViaDialog", _
                      "Async event loss occurred after the file-dialog arm boundary; reliable " & _
                      "file-input capture cannot be determined. AsyncEventsDroppedSinceArm=" & _
                      CStr(droppedSinceArm) & "."
        End If

        If m_fileDlgSeen Then
            WaitForFileDialogCapture = True
            Exit Function
        End If

        If IsTimeout(startTick, CDbl(timeoutMs)) Then
            LogSignalLine "[FILE-DIALOG-TIMEOUT] ctx=" & m_fileDlgOwnerContextId & _
                          " | timeoutMs=" & CStr(timeoutMs)
            Exit Do
        End If
        WaitHeartbeat 50
    Loop
End Function

Private Sub ResetFileDialogCaptureState()
    m_fileDlgArmed = False
    m_fileDlgSeen = False
    m_fileDlgOwnerContextId = vbNullString
    m_fileDlgHasElement = False
    m_fileDlgSharedId = vbNullString
    m_fileDlgMultipleKnown = False
    m_fileDlgMultiple = False
    m_fileDlgContextMissWarned = False
    m_fileDlgDroppedEventsAtArm = 0
End Sub

Private Function GetCdpSessionIdForContext(ByVal contextId As String) As String
    Dim targetCtx As String
    targetCtx = ResolveTargetContext(contextId)

    Dim params As New Dictionary
    params.Add "context", targetCtx

    ' Always resolve this operation's session fresh. A cached main-context CDP session may be
    ' wrong for an OOPIF/popup, or stale after navigation performed outside this wrapper.
    Dim raw As String
    raw = ExecuteBiDiCommand("goog:cdp.getSession", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=True, _
                             allowContextRetarget:=False)

    Dim json As Object
    Set json = ValidateProtocolResponse(raw, "goog:cdp.getSession")

    Dim sessionId As String
    sessionId = RequirePathString( _
        json, "result.session", ERR_BIDI_PROTOCOL, _
        "BiDi:ExecuteSetFileSelectionViaDialog", _
        "NativeFileChooserInterceptionUnavailable: goog:cdp.getSession returned no " & _
        "CDP session for context " & targetCtx & ".")

    ' Keep the existing main-context cache coherent for unrelated CDP features.
    If StrComp(targetCtx, m_mainContextId, vbBinaryCompare) = 0 Then
        m_cdpSessionId = sessionId
        m_consecutiveCdpFailures = 0
    End If

    GetCdpSessionIdForContext = sessionId
End Function

Private Sub BeginNativeFileChooserInterception(ByVal contextId As String, _
                                               ByVal cdpSessionId As String)
    ' Mark MAY-BE-ACTIVE before the state-changing CDP command. If the command reaches Chromium
    ' but its response is lost, cleanup still knows that it must send an explicit disable.
    m_fileChooserInterceptMayBeActive = True
    m_fileChooserInterceptSessionId = cdpSessionId
    m_fileChooserInterceptContextId = contextId

    SetNativeFileChooserInterceptionOnSession True, cdpSessionId
End Sub

Private Sub SetNativeFileChooserInterceptionOnSession(ByVal enabled As Boolean, _
                                                       ByVal cdpSessionId As String, _
                                                       Optional ByVal logSuccess As Boolean = True)
    If Len(cdpSessionId) = 0 Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:ExecuteSetFileSelectionViaDialog", _
                  "NativeFileChooserInterceptionUnavailable: CDP session id is empty."
    End If

    Dim cdpParams As New Dictionary
    cdpParams.Add "enabled", enabled

    ' cancel=False is the experimentally verified coexistence mode:
    ' suppress the native picker UI without synthesizing a site-visible cancel.
    cdpParams.Add "cancel", False

    Dim res As Object
    Set res = ExecuteCDPCommand("Page.setInterceptFileChooserDialog", cdpParams, _
                                True, True, cdpSessionId, enabled)

    If res Is Nothing Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:ExecuteSetFileSelectionViaDialog", _
                  "NativeFileChooserInterceptionUnavailable: CDP " & _
                  "Page.setInterceptFileChooserDialog returned no result object."
    End If

    If Not CBool(res("Ok")) Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:ExecuteSetFileSelectionViaDialog", _
                  "NativeFileChooserInterceptionUnavailable: CDP " & _
                  "Page.setInterceptFileChooserDialog failed: " & CStr(res("Error"))
    End If

    If m_debugMode And logSuccess Then
        Debug.Print "BiDi: Native file chooser interception " & _
                    IIf(enabled, "ENABLED", "DISABLED") & _
                    " (cancel=False, session=" & Left$(cdpSessionId, 16) & "...)."
    End If
End Sub

Private Sub ClearTrackedFileChooserInterception()
    m_fileChooserInterceptMayBeActive = False
    m_fileChooserInterceptSessionId = vbNullString
    m_fileChooserInterceptContextId = vbNullString
End Sub

Private Function TryDisableFileChooserInterceptionOnSession(ByVal cdpSessionId As String, _
                                                             Optional ByVal logSuccess As Boolean = True) As Boolean
    If Len(cdpSessionId) = 0 Then Exit Function

    On Error GoTo failed
    SetNativeFileChooserInterceptionOnSession False, cdpSessionId, logSuccess
    TryDisableFileChooserInterceptionOnSession = True
    Exit Function

failed:
    If m_debugMode Then
        Debug.Print "BiDi Warning: failed to disable native file chooser interception. " & _
                    Err.description
    End If
    Err.Clear
End Function

Private Function ReleaseTrackedFileChooserInterceptionBestEffort( _
    Optional ByVal tryFreshSession As Boolean = True) As Boolean

    If Not m_fileChooserInterceptMayBeActive Then
        ReleaseTrackedFileChooserInterceptionBestEffort = True
        Exit Function
    End If

    Dim oldSession As String
    oldSession = m_fileChooserInterceptSessionId

    If Len(oldSession) > 0 Then
        If TryDisableFileChooserInterceptionOnSession(oldSession, True) Then
            ClearTrackedFileChooserInterception
            ReleaseTrackedFileChooserInterceptionBestEffort = True
            Exit Function
        End If
    End If

    If tryFreshSession And Len(m_fileChooserInterceptContextId) > 0 Then
        On Error Resume Next
        Err.Clear
        Dim freshSession As String
        freshSession = GetCdpSessionIdForContext(m_fileChooserInterceptContextId)
        Dim freshErr As Long
        freshErr = Err.Number
        Err.Clear
        On Error GoTo 0

        If freshErr = 0 And Len(freshSession) > 0 Then
            If StrComp(freshSession, oldSession, vbBinaryCompare) <> 0 Or Len(oldSession) = 0 Then
                If TryDisableFileChooserInterceptionOnSession(freshSession, True) Then
                    ClearTrackedFileChooserInterception
                    ReleaseTrackedFileChooserInterceptionBestEffort = True
                    Exit Function
                End If
            End If
        End If
    End If

    ReleaseTrackedFileChooserInterceptionBestEffort = False
End Function

Private Sub RecoverResidualFileChooserInterceptionOnConnectBestEffort()
    ' This is the hard-reset insurance path. A fresh VBA object has no memory of an earlier
    ' interceptor, so on Chromium we explicitly send disabled=False-equivalent state (enabled=False)
    ' to every current browsing-context CDP session once at ConnectTo. Firefox/other BiDi
    ' implementations that do not support goog:cdp are silently left untouched.
    On Error GoTo Done

    Dim params As New Dictionary
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.getTree", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=True, _
                             allowContextRetarget:=False)

    Dim tree As Object
    Set tree = ValidateProtocolResponse(raw, "browsingContext.getTree")

    Dim roots As Collection
    Set roots = GetPathObject(tree, "result.contexts")
    If roots Is Nothing Then GoTo Done
    If roots.Count = 0 Then GoTo Done

    Dim contexts As New Collection
    CollectContextIdsForCleanup roots, contexts
    If contexts.Count = 0 Then GoTo Done

    Dim seenSessions As New Dictionary
    Dim i As Long
    Dim ctx As String
    Dim sessionId As String
    Dim chromiumDetected As Boolean
    Dim allDisabled As Boolean
    allDisabled = True

    For i = 1 To contexts.Count
        ctx = CStr(contexts(i))
        sessionId = TryGetCdpSessionIdForCleanup(ctx)

        If Len(sessionId) = 0 Then
            ' If the first probe cannot obtain goog:cdp, treat this as a non-Chromium browser.
            If Not chromiumDetected Then GoTo Done
        Else
            chromiumDetected = True
            If Not seenSessions.Exists(sessionId) Then
                seenSessions.Add sessionId, True
                If Not TryDisableFileChooserInterceptionOnSession(sessionId, False) Then
                    allDisabled = False
                    If Not m_fileChooserInterceptMayBeActive Then
                        m_fileChooserInterceptMayBeActive = True
                        m_fileChooserInterceptSessionId = sessionId
                        m_fileChooserInterceptContextId = ctx
                    End If
                    If m_debugMode Then
                        Debug.Print "BiDi Warning: ConnectTo could not confirm native file chooser " & _
                                    "interception cleanup for context " & Left$(ctx, 16) & "..."
                    End If
                End If
            End If
        End If
    Next i

    If chromiumDetected And allDisabled Then
        ClearTrackedFileChooserInterception
        If m_debugMode Then
            Debug.Print "BiDi: Native file chooser residual-state cleanup completed on ConnectTo."
        End If
    ElseIf chromiumDetected And Not allDisabled Then
        If m_debugMode Then
            Debug.Print "BiDi Warning: native file chooser residual-state cleanup remains pending."
        End If
    End If

Done:
    Err.Clear
End Sub

Private Sub RecoverResidualDownloadBehaviorOnConnectBestEffort()
    ' A fresh wrapper cannot know whether a previous VBA project left browser-global download
    ' behavior behind. Clear once after ConnectTo. Unsupported implementations are harmless.
    On Error GoTo failed

    Dim params As New Dictionary
    params.Add "downloadBehavior", Null

    m_downloadBehaviorCleanupRequired = True
    m_downloadBehaviorStateUnknown = True

    Dim failureDetail As String
    Dim raw As String
    raw = ExecuteBiDiCommand("browser.setDownloadBehavior", params, True, _
                             allowAmbiguousRetry:=False, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False)

    Dim json As Object
    Set json = WebJsonConverter.ParseJson(raw)
    If json Is Nothing Then
        failureDetail = "Malformed or empty browser.setDownloadBehavior response during residual cleanup."
        GoTo failed
    End If

    If json.Exists("error") Then
        Dim errType As String
        errType = LCase$(CStr(json("error")))
        If StrComp(errType, "unknown command", vbBinaryCompare) = 0 Or _
           StrComp(errType, "unsupported operation", vbBinaryCompare) = 0 Then
            m_downloadBehaviorCleanupRequired = False
            m_downloadBehaviorStateUnknown = False
            If m_debugMode Then Debug.Print "BiDi: browser.setDownloadBehavior is unsupported; residual sweep skipped."
            GoTo Done
        End If
        failureDetail = "[" & errType & "] " & GetPathString(json, "message")
        GoTo failed
    End If

    m_downloadBehaviorCleanupRequired = False
    m_downloadBehaviorStateUnknown = False
    If m_debugMode Then Debug.Print "BiDi: Native download-behavior residual-state cleanup completed on ConnectTo."
    GoTo Done

failed:
    m_downloadBehaviorStateUnknown = True
    If Len(failureDetail) = 0 Then
        If Err.Number <> 0 Then
            failureDetail = "Error #" & CStr(Err.Number) & ": " & Err.description
        Else
            failureDetail = "Residual cleanup failed without a VBA error code or protocol diagnostic."
        End If
    End If
    If m_debugMode Then
        Debug.Print "BiDi CRITICAL: browser.setDownloadBehavior residual cleanup could not be confirmed. " & _
                    "Download execution is blocked until an explicit setter or clear succeeds. " & _
                    failureDetail
    End If

Done:
    Err.Clear
End Sub

Private Function IsUnsupportedDownloadBehaviorError(ByVal errNum As Long, _
                                                    ByVal errSrc As String, _
                                                    ByVal errDesc As String) As Boolean
    If errNum <> ERR_BIDI_PROTOCOL Then Exit Function
    If InStr(1, errSrc, "browser.setDownloadBehavior", vbTextCompare) = 0 Then Exit Function
    IsUnsupportedDownloadBehaviorError = _
        (InStr(1, errDesc, "[unknown command]", vbTextCompare) > 0 Or _
         InStr(1, errDesc, "[unsupported operation]", vbTextCompare) > 0)
End Function


Private Function TryGetCdpSessionIdForCleanup(ByVal contextId As String) As String
    On Error GoTo failed
    TryGetCdpSessionIdForCleanup = GetCdpSessionIdForContext(contextId)
    Exit Function
failed:
    Err.Clear
    TryGetCdpSessionIdForCleanup = vbNullString
End Function

Private Sub CollectContextIdsForCleanup(ByVal nodes As Collection, ByRef output As Collection)
    Dim node As Variant
    For Each node In nodes
        If IsObject(node) Then
            If node.Exists("context") Then output.Add CStr(node("context"))
            Dim childContexts As Object
            If TryGetObjectField(node, "children", childContexts) Then
                CollectContextIdsForCleanup childContexts, output
            End If
        End If
    Next node
End Sub

Private Function PerformSetFiles(ByVal contextId As String, _
                                 ByVal sharedId As String, _
                                 ByVal paths As Variant, _
                                 Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                 Optional ByVal waitNetworkIdle As Boolean = True, _
                                 Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS) As String
    RaiseIfRealmRoutedForInput contextId, "File selection (input.setFiles)", "PerformSetFiles"
    If Not IsArray(paths) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:PerformSetFiles", "Internal: paths must be an array."
    End If
    If UBound(paths) < LBound(paths) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:PerformSetFiles", "No file paths supplied for file input."
    End If

    Dim files As New Collection, i As Long
    For i = LBound(paths) To UBound(paths)
        files.Add CStr(paths(i))
    Next i

    Dim params As New Dictionary
    params.Add "context", contextId
    params.Add "element", NewElementReference(sharedId)
    params.Add "files", files

    Dim strRes As String
    strRes = ExecuteBiDiCommand("input.setFiles", params, _
                                allowAmbiguousRetry:=False, _
                                allowContextRetarget:=(contextId = m_mainContextId), _
                                commandTimeoutMs:=ResolveTransportTimeout(maxTimeoutMs))
    ValidateProtocolResponse strRes, "input.setFiles"
    If waitNetworkIdle Then RunRequiredSpaSync contextId, minStableMs, maxTimeoutMs
    PerformSetFiles = strRes
End Function

Private Function BuildNativeKeyActions(ByVal text As String, _
                                       ByVal callerName As String, _
                                       Optional ByVal selectAllFirst As Boolean = False) As Collection

    Dim keyActions As New Collection

    If selectAllFirst Then
        AppendModifierChord keyActions, ChrW(&HE009&), "a"
    End If
    Dim i As Long
    Dim ch As String
    Dim codeUnit As Long
    Dim nextCodeUnit As Long
    Dim skipNext As Boolean

    For i = 1 To Len(text)
        If skipNext Then
            skipNext = False
        Else
            ch = Mid$(text, i, 1)

            ' AscW returns a signed Integer. Normalize to an unsigned UTF-16 code unit.
            codeUnit = CLng(AscW(ch)) And &HFFFF&

            If codeUnit >= &HD800& And codeUnit <= &HDBFF& Then
                If i >= Len(text) Then
                    Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                        "InvalidNativeKeyText: malformed UTF-16 at code-unit position " & _
                        CStr(i) & "; high surrogate U+" & Right$("0000" & Hex$(codeUnit), 4) & _
                        " is not followed by a low surrogate."
                End If

                nextCodeUnit = CLng(AscW(Mid$(text, i + 1, 1))) And &HFFFF&
                If nextCodeUnit < &HDC00& Or nextCodeUnit > &HDFFF& Then
                    Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                        "InvalidNativeKeyText: malformed UTF-16 at code-unit position " & _
                        CStr(i) & "; high surrogate U+" & Right$("0000" & Hex$(codeUnit), 4) & _
                        " is followed by U+" & Right$("0000" & Hex$(nextCodeUnit), 4) & _
                        " instead of a low surrogate."
                End If

                ' Send one complete supplementary scalar as one WebDriver key value.
                AppendKeyStroke keyActions, Mid$(text, i, 2)
                skipNext = True

            ElseIf codeUnit >= &HDC00& And codeUnit <= &HDFFF& Then
                Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                    "InvalidNativeKeyText: malformed UTF-16 at code-unit position " & _
                    CStr(i) & "; lone low surrogate U+" & Right$("0000" & Hex$(codeUnit), 4) & "."

            Else
                Select Case codeUnit
                    Case 13 ' CR -> Enter (also swallow following LF if present: CRLF)
                        AppendKeyStroke keyActions, ChrW(&HE007&) ' U+E007 = Enter (W3C key code)
                        If i < Len(text) Then
                            nextCodeUnit = CLng(AscW(Mid$(text, i + 1, 1))) And &HFFFF&
                            If nextCodeUnit = 10 Then skipNext = True
                        End If
                    Case 10 ' LF -> Enter
                        AppendKeyStroke keyActions, ChrW(&HE007&)
                    Case 9  ' Tab
                        AppendKeyStroke keyActions, ChrW(&HE004&) ' U+E004 = Tab
                    Case 8  ' Backspace
                        AppendKeyStroke keyActions, ChrW(&HE003&) ' U+E003 = Backspace
                    Case Else
                        AppendKeyStroke keyActions, ch
                End Select
            End If
        End If
    Next i

    Set BuildNativeKeyActions = keyActions
End Function

Private Function PerformNativeKeyInput(ByVal contextId As String, _
                                       ByVal keyActions As Collection, _
                                       Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                       Optional ByVal waitNetworkIdle As Boolean = True, _
                                       Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS) As String
    RaiseIfRealmRoutedForInput contextId, "Native key input (useNativeKeys:=True, input.performActions)", "PerformNativeKeyInput"

    Dim source As New Dictionary
    source.Add "type", "key"
    source.Add "id", "kbd_main"
    source.Add "actions", keyActions

    Dim sources As New Collection: sources.Add source

    Dim params As New Dictionary
    params.Add "context", contextId
    params.Add "actions", sources

    Dim strRes As String
    strRes = ExecuteBiDiCommand("input.performActions", params, _
                                allowAmbiguousRetry:=False, _
                                allowContextRetarget:=(contextId = m_mainContextId), _
                                commandTimeoutMs:=ResolveTransportTimeout(maxTimeoutMs))
    ValidateProtocolResponse strRes, "input.performActions"
    If waitNetworkIdle Then RunRequiredSpaSync contextId, minStableMs, maxTimeoutMs
    PerformNativeKeyInput = strRes
End Function

Private Sub AppendModifierChord(ByRef actions As Collection, ByVal modifierValue As String, ByVal keyValue As String)
    Dim modifierDown As New Dictionary
    modifierDown.Add "type", "keyDown"
    modifierDown.Add "value", modifierValue
    actions.Add modifierDown

    Dim KeyDown As New Dictionary
    KeyDown.Add "type", "keyDown"
    KeyDown.Add "value", keyValue
    actions.Add KeyDown

    Dim KeyUp As New Dictionary
    KeyUp.Add "type", "keyUp"
    KeyUp.Add "value", keyValue
    actions.Add KeyUp

    Dim modifierUp As New Dictionary
    modifierUp.Add "type", "keyUp"
    modifierUp.Add "value", modifierValue
    actions.Add modifierUp
End Sub

Private Sub AppendKeyStroke(ByRef actions As Collection, ByVal Value As String)
    Dim dn As New Dictionary
    dn.Add "type", "keyDown"
    dn.Add "value", Value
    actions.Add dn

    Dim up As New Dictionary
    up.Add "type", "keyUp"
    up.Add "value", Value
    actions.Add up
End Sub

' Trusted click is used only when the target is topmost at its center. Callers that require
' real user activation can disable the node-addressed synthetic fallback.
Private Function PerformTrustedClick(ByVal contextId As String, _
                                     ByVal args As Collection, _
                                     ByVal timeout As Long, _
                                     Optional ByVal allowSyntheticFallback As Boolean = True) As String

    RaiseIfRealmRoutedForInput contextId, "UseTrustedClick=True (input.performActions)", "PerformTrustedClick"

    Dim elemArg As Object: Set elemArg = args(1)
    Dim sharedId As String: sharedId = CStr(elemArg("sharedId"))

    ' A hit-test failure is not equivalent to a genuine hit=0 result. The strict helper raises
    ' on transport/protocol/parse/contract failures, so synthetic fallback is considered only
    ' after a successfully evaluated hit=0 verdict.
    Dim onTarget As Boolean, missReason As String
    onTarget = RequireTrustedHitTestResult(contextId, args, missReason)

    ' A zero-size box is usually transient (the node exists before the page lays it out, e.g.
    ' Power BI visuals). Re-test for a bounded time instead of falling back at once: a synthetic
    ' click on such a node is silently ignored by pages that need real pointer input.
    If Not onTarget Then
        If IsZeroBoxMiss(missReason) Then
            onTarget = WaitTrustedTargetLayout(contextId, args, timeout, missReason)
        End If
    End If

    If onTarget Then
        Dim ptrActions As New Collection
        ptrActions.Add BuildPointerMove(sharedId, 0, 0)
        ptrActions.Add BuildPointerButton("pointerDown", 0)
        ptrActions.Add BuildPointerButton("pointerUp", 0)

        Dim ptrParams As New Dictionary: ptrParams.Add "pointerType", "mouse"
        Dim source As New Dictionary
        source.Add "type", "pointer": source.Add "id", "mouse_main"
        source.Add "parameters", ptrParams: source.Add "actions", ptrActions
        Dim sources As New Collection: sources.Add source
        Dim params As New Dictionary
        params.Add "context", contextId: params.Add "actions", sources

        Dim res As String, trustedOk As Boolean
        Dim tcErrNum As Long, tcErrDesc As String, tcErrSrc As String
        On Error Resume Next
        Err.Clear
        res = ExecuteBiDiCommand("input.performActions", params, _
                                 allowAmbiguousRetry:=False, _
                                 allowContextRetarget:=(contextId = m_mainContextId), _
                                 commandTimeoutMs:=ResolveTransportTimeout(timeout))
        tcErrNum = Err.Number: tcErrDesc = Err.description: tcErrSrc = Err.source
        trustedOk = (tcErrNum = 0)
        On Error GoTo 0
        If trustedOk Then
            ValidateProtocolResponse res, "input.performActions"
            If m_debugMode Then Debug.Print "BiDi: TRUSTED click (on-target)."
            PerformTrustedClick = res
            Exit Function
        End If
        ' Timeout or connection loss after dispatch is ambiguous: the pointer click may already
        ' have fired, so never fall back to a second JS click.
        If IsAmbiguousDispatchFailure(tcErrNum, tcErrSrc, tcErrDesc) Then Err.Raise tcErrNum, tcErrSrc, tcErrDesc
        If Not allowSyntheticFallback Then Err.Raise tcErrNum, tcErrSrc, tcErrDesc
        ' Fallback is safe only after a non-ambiguous pointer failure.
    Else
        ' A covered target must not receive a coordinate click because it would hit the front
        ' element; the default fallback addresses the intended node directly.
        LogTrustedHitMiss missReason, allowSyntheticFallback
        If Not allowSyntheticFallback Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:PerformTrustedClick", _
                      "TrustedClickRequired: the target center is not topmost; synthetic fallback is disabled." & _
                      " (" & missReason & ")"
        End If
        If m_debugMode Then Debug.Print "BiDi: not on-target; node click fallback."
    End If

    PerformTrustedClick = CallScript(GetActionJs("click"), args, contextId, True, , timeout, _
                                     allowAmbiguousRetry:=False)
End Function

Private Function RequireTrustedHitTestResult(ByVal contextId As String, _
                                             ByVal args As Collection, _
                                             Optional ByRef missReason As String) As Boolean
    Dim rawRes As String
    rawRes = CallScript(HitTestJs(), args, contextId, True, False, 5000, _
                        Silent:=False, allowAmbiguousRetry:=True)

    Dim cleanValue As Variant
    Assign cleanValue, GetCleanResult(rawRes)

    If VarType(cleanValue) <> vbString Then
        RaiseTrustedHitTestIndeterminate "hit-test completed without a usable verdict"
    End If

    ' Top-level fast path is unchanged: no getTree/locateNodes round trips.
    ' A local hit in an iframe is provisional until EVERY ancestor is checked.
    Dim verdict As String: verdict = CStr(cleanValue)
    If Left$(verdict, 10) = "hit=frame;" Then
        verdict = CompleteTrustedFrameHitTest(contextId, verdict)
    End If

    ' Definitive verdicts: hit=1 | hit=0;<reason>[;<front element>].
    ' hit=? is not a miss and must not authorize the synthetic fallback.
    If verdict = "hit=1" Then
        missReason = vbNullString
        RequireTrustedHitTestResult = True
    ElseIf verdict = "hit=0" Or Left$(verdict, 6) = "hit=0;" Then
        missReason = Mid$(verdict, 7)
        RequireTrustedHitTestResult = False
    ElseIf Left$(verdict, 6) = "hit=?;" Then
        RaiseTrustedHitTestIndeterminate Mid$(verdict, 7)
    Else
        RaiseTrustedHitTestIndeterminate "unexpected hit-test verdict '" & Left$(verdict, 120) & "'"
    End If
End Function

Private Sub RaiseTrustedHitTestIndeterminate(ByVal detail As String)
    Err.Raise ERR_ACTION_FAILED, "BiDi:PerformTrustedClick", _
              "TrustedClickHitTestIndeterminate: " & detail & _
              "; synthetic fallback was not attempted."
End Sub

' Walk only the actual ancestors of this target. No observer, persistent frame
' cache, URL matching, index matching, or document-order assumption is needed.
' The one-level getTree query also works when child and parent are cross-origin.
' Bound the entire extra ancestor traversal, not a full timeout per command.
Private Function CompleteTrustedFrameHitTest(ByVal contextId As String, _
                                              ByVal verdict As String) As String
    Const MAX_FRAME_DEPTH As Long = 20
    Dim started As Currency: started = socket_.NowTicks()
    Dim childCtx As String: childCtx = contextId
    Dim depth As Long, parentCtx As String, ownerRef As String, pointJson As String

    Do While Left$(verdict, 10) = "hit=frame;"
        depth = depth + 1
        If depth > MAX_FRAME_DEPTH Then RaiseTrustedHitTestIndeterminate "frame-depth-limit"

        ' Keep JSON numbers inside a string until the next JS realm parses them.
        ' This avoids VBA regional decimal separators and large-number coercion.
        pointJson = Mid$(verdict, 11)
        If Len(pointJson) = 0 Or Len(pointJson) > 160 Then _
            RaiseTrustedHitTestIndeterminate "invalid-frame-point"

        parentCtx = TrustedFrameParentId(childCtx, started)
        ownerRef = TrustedFrameOwnerSharedId(parentCtx, childCtx, started)
        verdict = TrustedFrameParentVerdict(parentCtx, ownerRef, pointJson, started)
        childCtx = parentCtx
    Loop

    Dim outcome As String
    If verdict = "hit=1" Then
        outcome = "hit"
    ElseIf verdict = "hit=0" Or Left$(verdict, 6) = "hit=0;" Then
        outcome = "blocked"
    Else
        outcome = "indeterminate"
    End If
    LogSignalLine "[TRUSTED-FRAME-HITTEST] depth=" & CStr(depth) & _
                  " | outcome=" & outcome & " | elapsedMs=" & Format$(socket_.elapsedMs(started), "0")
    CompleteTrustedFrameHitTest = verdict
End Function

Private Function TrustedFrameRemainingMs(ByVal started As Currency) As Long
    Const FRAME_HITTEST_BUDGET_MS As Long = 5000
    Dim remaining As Double
    remaining = CDbl(FRAME_HITTEST_BUDGET_MS) - socket_.elapsedMs(started)
    If remaining < 1# Then RaiseTrustedHitTestIndeterminate "frame-hit-test-budget-exhausted"
    TrustedFrameRemainingMs = CLng(Fix(remaining))
End Function

Private Function TrustedFrameParentId(ByVal childCtx As String, _
                                      ByVal started As Currency) As String
    Dim params As New Dictionary
    params.Add "root", childCtx
    params.Add "maxDepth", 0
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.getTree", params, True, _
                             allowAmbiguousRetry:=False, allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=TrustedFrameRemainingMs(started))

    Dim parsed As Object: Set parsed = ValidateProtocolResponse(raw, "browsingContext.getTree")
    Dim roots As Object: Set roots = GetPathObject(parsed, "result.contexts")
    If roots Is Nothing Then RaiseTrustedHitTestIndeterminate "missing-context-tree"
    If Not TypeOf roots Is Collection Then RaiseTrustedHitTestIndeterminate "invalid-context-tree"
    If roots.Count <> 1 Then RaiseTrustedHitTestIndeterminate "unexpected-context-tree-count"

    Dim v As Variant
    Assign v, GetPathValue(parsed, "result.contexts.0.context")
    If VarType(v) <> vbString Then RaiseTrustedHitTestIndeterminate "invalid-child-context-id"
    If StrComp(CStr(v), childCtx, vbBinaryCompare) <> 0 Then _
        RaiseTrustedHitTestIndeterminate "child-context-mismatch"

    Assign v, GetPathValue(parsed, "result.contexts.0.parent")
    If VarType(v) <> vbString Then RaiseTrustedHitTestIndeterminate "parent-context-unavailable"
    TrustedFrameParentId = CStr(v)
    If Len(TrustedFrameParentId) = 0 Or StrComp(TrustedFrameParentId, childCtx, vbBinaryCompare) = 0 Then _
        RaiseTrustedHitTestIndeterminate "invalid-parent-context-id"
End Function

Private Function TrustedFrameOwnerSharedId(ByVal parentCtx As String, _
                                            ByVal childCtx As String, _
                                            ByVal started As Currency) As String
    Dim locatorValue As New Dictionary: locatorValue.Add "context", childCtx
    Dim locator As New Dictionary: locator.Add "type", "context": locator.Add "value", locatorValue
    Dim params As New Dictionary: params.Add "context", parentCtx: params.Add "locator", locator

    ' The Context Locator identifies the actual container node in the parent
    ' document. An XPath/URL/frame-index fallback could select a different frame.
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.locateNodes", params, True, _
                             allowAmbiguousRetry:=False, allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=TrustedFrameRemainingMs(started))
    Dim parsed As Object: Set parsed = ValidateProtocolResponse(raw, "browsingContext.locateNodes")
    Dim nodes As Object: Set nodes = GetPathObject(parsed, "result.nodes")
    If nodes Is Nothing Then RaiseTrustedHitTestIndeterminate "missing-frame-owner-nodes"
    If Not TypeOf nodes Is Collection Then RaiseTrustedHitTestIndeterminate "invalid-frame-owner-nodes"
    If nodes.Count <> 1 Then RaiseTrustedHitTestIndeterminate "frame-owner-not-unique"
    If GetPathString(parsed, "result.nodes.0.type") <> "node" Then _
        RaiseTrustedHitTestIndeterminate "invalid-frame-owner-node-type"

    Dim v As Variant
    Assign v, GetPathValue(parsed, "result.nodes.0.sharedId")
    If VarType(v) <> vbString Then RaiseTrustedHitTestIndeterminate "invalid-frame-owner-shared-id"
    TrustedFrameOwnerSharedId = CStr(v)
    If Len(TrustedFrameOwnerSharedId) = 0 Then RaiseTrustedHitTestIndeterminate "empty-frame-owner-shared-id"
End Function

Private Function TrustedFrameParentVerdict(ByVal parentCtx As String, _
                                            ByVal ownerRef As String, _
                                            ByVal pointJson As String, _
                                            ByVal started As Currency) As String
    Dim args As New Collection
    args.Add NewElementReference(ownerRef)
    args.Add NewLocalValue("string", pointJson)
    Dim target As New Dictionary: target.Add "context", parentCtx
    Dim remaining As Long: remaining = TrustedFrameRemainingMs(started)
    Dim params As New Dictionary
    params.Add "target", target
    params.Add "arguments", args
    params.Add "functionDeclaration", WrapInSafetyShell(TrustedParentHitTestJs(), remaining)
    params.Add "awaitPromise", True

    ' Use the same Safety Shell contract as CallScript, but bind this intermediate
    ' read to the exact parent: a normal main-context retarget/recovery must not
    ' carry the old owner reference or coordinates over to another tab.
    Dim raw As String
    raw = ExecuteBiDiCommand("script.callFunction", params, True, _
                             allowAmbiguousRetry:=False, allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=TrustedFrameRemainingMs(started))
    Dim parsed As Object: Set parsed = ValidateProtocolResponse(raw, "script.callFunction")
    If GetPathString(parsed, "result.type") <> "success" Then _
        RaiseTrustedHitTestIndeterminate "parent-script-not-successful"
    Dim result As Object: Set result = UnwrapSafetyShell(parsed, "script.callFunction")
    Dim v As Variant
    Assign v, GetPathValue(result, "value")
    If VarType(v) <> vbString Then RaiseTrustedHitTestIndeterminate "invalid-parent-hit-test-verdict"
    TrustedFrameParentVerdict = CStr(v)
End Function

Private Function IsZeroBoxMiss(ByVal missReason As String) As Boolean
    IsZeroBoxMiss = (missReason = "zero-box" Or Left$(missReason, 9) = "zero-box;")
End Function

' Re-runs the trusted hit-test until the target gets a box, its miss reason changes (for example
' to covered, which keeps the normal miss handling), or the bounded wait expires. Hit-test
' errors (stale node, transport) propagate exactly as on the first test.
Private Function WaitTrustedTargetLayout(ByVal contextId As String, _
                                         ByVal args As Collection, _
                                         ByVal timeout As Long, _
                                         ByRef missReason As String) As Boolean
    ' TIMEOUT is the action's maxTimeoutMs (default 10000), so callers can extend the wait.
    Dim budgetMs As Long: budgetMs = timeout
    If budgetMs <= 0 Then budgetMs = TRUSTED_ZERO_BOX_WAIT_MS

    Dim startTick As Currency: startTick = socket_.NowTicks()
    Dim polls As Long
    Do
        WaitHeartbeat TRUSTED_ZERO_BOX_POLL_MS
        polls = polls + 1
        missReason = ""
        If RequireTrustedHitTestResult(contextId, args, missReason) Then
            LogSignalLine "[TRUSTED-HITTEST-WAIT] reason=zero-box | outcome=laid-out" & _
                          " | waitedMs=" & Format$(socket_.elapsedMs(startTick), "0") & _
                          " | polls=" & CStr(polls)
            WaitTrustedTargetLayout = True
            Exit Function
        End If
        If Not IsZeroBoxMiss(missReason) Then Exit Do
        If socket_.elapsedMs(startTick) >= budgetMs Then Exit Do
    Loop

    LogSignalLine "[TRUSTED-HITTEST-WAIT] reason=zero-box | outcome=" & _
                  IIf(IsZeroBoxMiss(missReason), "timeout", "changed") & _
                  " | waitedMs=" & Format$(socket_.elapsedMs(startTick), "0") & _
                  " | polls=" & CStr(polls) & " | budgetMs=" & CStr(budgetMs)
End Function

' Both the local and ancestor checks use document-level hit testing before
' descending exposed Shadow Roots. Testing only a ShadowRoot can miss a page overlay.
Private Function TrustedHitTestCommonJs() As String
    Dim js As String
    js = "const deepHit=(x,y)=>{let n=document.elementFromPoint(x,y),g=0;"
    js = js & "while(n&&n.shadowRoot&&g++<10){const d=n.shadowRoot.elementFromPoint(x,y);if(!d||d===n)break;n=d;}return n;};"
    js = js & "const miss=(n)=>{if(!n)return 'hit=0;no-element';"
    js = js & "const c=(typeof n.className==='string')?n.className.trim().split(/\s+/).slice(0,2).join('.'):'';"
    js = js & "const l=String((n.getAttribute&&n.getAttribute('aria-label'))||n.textContent||'').slice(0,200)"
    js = js & ".replace(/\s+/g,' ').replace(/[|;]/g,'/').trim().slice(0,30);"
    js = js & "return 'hit=0;covered;'+n.tagName+(n.id?'#'+n.id:'')+(c?'.'+c:'')+(l?' ['+l+']':'');};"
    js = js & "const pass=(x,y)=>(window===window.top?'hit=1':'hit=frame;'+JSON.stringify([x,y]));"
    TrustedHitTestCommonJs = js
End Function

Private Function HitTestJs() As String
    Dim js As String
    js = "const e=arguments[0]; if(!e||!e.isConnected)throw new Error('STALE_ELEMENT'); "
    js = js & "e.scrollIntoView({block:'center',inline:'center',behavior:'instant'}); "
    ' A detached node after scrollIntoView must still take the existing stale retry path.
    js = js & "if(!e.isConnected)throw new Error('STALE_ELEMENT'); "
    js = js & "if(window.__vbaIdleProbe) window.__vbaIdleProbe.lastMutationTs = performance.now(); "
    js = js & "const r=e.getBoundingClientRect(); if(!(r.width>0||r.height>0)) return 'hit=0;zero-box'; "
    ' Preserve the first-rect in-view center used by the original trusted click.
    js = js & "const f=e.getClientRects()[0]||r, cx=Math.floor((Math.max(0,f.left)+Math.min(innerWidth,f.right))/2), "
    js = js & "cy=Math.floor((Math.max(0,f.top)+Math.min(innerHeight,f.bottom))/2); "
    js = js & TrustedHitTestCommonJs()
    js = js & "const top=deepHit(cx,cy); "
    js = js & "const within=(n)=>{let x=n,h=0;while(x&&h++<20){if(x===e||e.contains(x))return true;"
    js = js & "const r=x.getRootNode?x.getRootNode():null;if(r&&r.host){x=r.host;continue;}break;}return false;}; "
    ' Same-origin and cross-origin iframe ancestors now use the SAME BiDi path.
    ' The local hit alone is not a permission to dispatch inside a child context.
    js = js & "if(within(top))return pass(cx,cy);return miss(top);"
    HitTestJs = js
End Function

Private Function TrustedParentHitTestJs() As String
    Dim js As String
    js = "const q=arguments[0],bad=(reason)=>'hit=?;'+reason;let point;"
    js = js & "try{point=JSON.parse(arguments[1]);}catch(_){return bad('invalid-frame-point');}"
    js = js & "if(!Array.isArray(point)||point.length!==2||!point.every(Number.isFinite))return bad('invalid-frame-point');"
    js = js & "if(!q||!q.isConnected||q.ownerDocument!==document||!['iframe','frame'].includes(q.localName))return bad('invalid-frame-owner');"

    ' BiDi pointer dispatch can miss the target in a scaled iframe even when
    ' the mapped hit-test point is correct. Allow only ordinary layouts and
    ' translations; reject scale, zoom, rotation, skew, perspective and 3D.
    ' Examine composed ancestors too, because they may supply the transform.
    js = js & "let g=0;for(let n=q;n;){if(++g>256)return bad('frame-ancestor-limit');const s=getComputedStyle(n);"
    js = js & "if((s.zoom&&s.zoom!=='normal'&&Number(s.zoom)!==1)||(s.perspective&&s.perspective!=='none')||(s.rotate&&s.rotate!=='none'&&s.rotate!=='0deg')||(s.scale&&s.scale!=='none'&&s.scale!=='1'))return bad('unsupported-transform');"
    js = js & "if(s.transform&&s.transform!=='none'){const m=new DOMMatrixReadOnly(s.transform);"
    js = js & "if(!m.is2D||Math.abs(m.b)>1e-8||Math.abs(m.c)>1e-8||Math.abs(m.a-1)>1e-8||Math.abs(m.d-1)>1e-8)return bad('unsupported-transform-or-scale');}"
    js = js & "n=n.assignedSlot||n.parentElement||n.getRootNode().host||null;}"
    js = js & "const b=q.getBoundingClientRect(),s=getComputedStyle(q);"
    js = js & "if(q.offsetWidth<=0||q.offsetHeight<=0||b.width<=0||b.height<=0)return bad('invalid-frame-box');"
    js = js & "const kx=b.width/q.offsetWidth,ky=b.height/q.offsetHeight;"
    js = js & "const x=b.left+(q.clientLeft+(parseFloat(s.paddingLeft)||0)+point[0])*kx;"
    js = js & "const y=b.top+(q.clientTop+(parseFloat(s.paddingTop)||0)+point[1])*ky;"
    js = js & "if(!Number.isFinite(x)||!Number.isFinite(y))return bad('invalid-frame-point');"
    js = js & TrustedHitTestCommonJs()
    js = js & "const front=deepHit(x,y);if(front===q)return pass(x,y);"
    ' If hit testing stops at the owner's own Shadow host (closed or otherwise
    ' inaccessible root), a miss is not proven; never choose synthetic fallback.
    js = js & "let root=q.getRootNode(),h=0;while(root&&root.host&&h++<20){if(front===root.host)return bad('frame-shadow-boundary');root=root.host.getRootNode();}"
    js = js & "return miss(front);"
    TrustedParentHitTestJs = js
End Function

Private Sub LogTrustedHitMiss(ByVal missReason As String, ByVal allowSyntheticFallback As Boolean)
    Dim reasonCode As String, frontDesc As String
    Dim sep As Long: sep = InStr(1, missReason, ";", vbBinaryCompare)
    If sep > 0 Then
        reasonCode = Left$(missReason, sep - 1)
        frontDesc = Mid$(missReason, sep + 1)
    Else
        reasonCode = missReason
    End If
    If Len(reasonCode) = 0 Then reasonCode = "unspecified"

    Dim line As String
    line = "[TRUSTED-HITTEST] hit=0 | reason=" & reasonCode
    If Len(frontDesc) > 0 Then line = line & " | top=" & frontDesc
    line = line & " | outcome=" & IIf(allowSyntheticFallback, "synthetic-fallback", "refused")
    LogSignalLine line
End Sub

Private Function BuildPointerMove(ByVal sharedId As String, _
                                  ByVal x As Long, _
                                  ByVal y As Long) As Dictionary
    Dim elemRef As Dictionary: Set elemRef = NewElementReference(sharedId)

    Dim origin As New Dictionary
    origin.Add "type", "element"
    origin.Add "element", elemRef

    Dim mv As New Dictionary
    mv.Add "type", "pointerMove"
    mv.Add "x", x
    mv.Add "y", y
    mv.Add "duration", 0
    mv.Add "origin", origin

    Set BuildPointerMove = mv
End Function

Private Function BuildPointerButton(ByVal actionType As String, _
                                    ByVal button As Long) As Dictionary
    Dim a As New Dictionary
    a.Add "type", actionType
    a.Add "button", button
    Set BuildPointerButton = a
End Function

Private Function ExecuteSelectValueCore(ByVal locatorKind As ElementLocatorKind, _
                                        ByVal locator As Variant, _
                                        ByVal valueOrText As String, _
                                        ByVal selectByText As Boolean, _
                                        ByVal searchTimeoutMs As Long, _
                                        ByVal waitNetworkIdle As Boolean, _
                                        ByVal maxTimeoutMs As Long, _
                                        ByVal contextId As String, _
                                        ByVal callerName As String) As String
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    Dim sharedId As String
    sharedId = ResolveElementSharedId( _
        locatorKind, locator, targetCtx, searchTimeoutMs, callerName, _
        preferVisible:=PrefersVisibleTarget("select"))

    Dim elementArgs As Collection: Set elementArgs = NewElementArgs(sharedId)
    Dim isStandardSelect As Boolean
    isStandardSelect = RequireBooleanResult(GetCleanResult(CallScript( _
        "return arguments[0].tagName==='SELECT';", elementArgs, targetCtx, _
        False, False, 2000, Silent:=True, allowAmbiguousRetry:=True)), _
        callerName, "standard-select probe")

    If isStandardSelect Then
        Dim jsKey As String
        If selectByText Then jsKey = "select_text" Else jsKey = "select"
        ExecuteSelectValueCore = ExecuteBaseAction( _
            targetCtx, jsKey, NewElementArgs(sharedId, valueOrText), waitNetworkIdle, _
            DEFAULT_IDLE_STABLE_MS, True, DEFAULT_STALE_RETRIES, maxTimeoutMs, _
            False, locatorKind, locator, searchTimeoutMs, callerName)
    Else
        Call ExecuteBaseAction(targetCtx, "click", elementArgs, False, _
                               DEFAULT_IDLE_STABLE_MS, True, DEFAULT_STALE_RETRIES, _
                               maxTimeoutMs, False, locatorKind, locator, _
                               searchTimeoutMs, callerName)

        ExecuteSelectValueCore = ExecuteUniqueVisibleRoleOptionClick( _
            targetCtx, valueOrText, searchTimeoutMs, waitNetworkIdle, maxTimeoutMs, _
            callerName)
    End If
End Function

Public Function ExecuteSelectValue(ByVal xpath As Variant, _
                                   ByVal valueOrText As String, _
                                   Optional ByVal selectByText As Boolean = False, _
                                   Optional ByVal searchTimeoutMs As Long = 10000, _
                                   Optional ByVal waitNetworkIdle As Boolean = True, _
                                   Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                   Optional ByVal contextId As String = "", _
                                   Optional ByVal searchShadow As Boolean = False, _
                                   Optional ByVal requireUnlocker As Boolean = False) As String
    Const METHOD_NAME As String = "ExecuteSelectValue"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    ExecuteSelectValue = ExecuteSelectValueCore( _
        kind, xpath, valueOrText, selectByText, searchTimeoutMs, _
        waitNetworkIdle, maxTimeoutMs, contextId, METHOD_NAME)
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

Private Function ExecuteBrowsingContextLocateNodes(ByVal xpath As String, _
                                                  Optional ByVal contextId As String = "", _
                                                  Optional ByVal Silent As Boolean = False) As String
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    If IsRealmRoutedContext(targetCtx) Then
        ExecuteBrowsingContextLocateNodes = ExecuteRealmLocateNodes(xpath, targetCtx, Silent)
        Exit Function
    End If
    Dim params As New Dictionary, locator As New Dictionary
    locator.Add "type", "xpath": locator.Add "value", xpath
    params.Add "context", targetCtx: params.Add "locator", locator
    
    ExecuteBrowsingContextLocateNodes = ExecuteBiDiCommand("browsingContext.locateNodes", params, Silent, _
                                allowContextRetarget:=(targetCtx = m_mainContextId))
End Function

' Custom role-option resolution traverses both the document tree and open ShadowRoots.
' It preserves exact normalized text, strict visibility, and ambiguity rejection.
Private Function TryResolveUniqueVisibleRoleOptionDeepOnce(ByVal optionText As String, _
                                                            ByVal targetCtx As String, _
                                                            ByRef state As String, _
                                                            ByRef candidateCount As Long, _
                                                            ByRef visibleCount As Long) As String
    Dim params As New Dictionary
    Dim targetDic As New Dictionary
    Dim args As New Collection
    Dim functionDeclaration As String

    functionDeclaration = "function(t){" & _
        "const norm=s=>String(s==null?'':s).replace(/\s+/g,' ').trim();" & _
        "const vis=e=>{if(!e||!e.isConnected)return false;const s=getComputedStyle(e),r=e.getBoundingClientRect();" & _
        "return s.display!=='none'&&s.visibility!=='hidden'&&parseFloat(s.opacity||'1')>0&&" & _
        "(r.width>0||r.height>0||e.getClientRects().length>0);};" & _
        "const matches=[];const walk=r=>{for(const e of r.querySelectorAll('[role=option]')){" & _
        "if(norm(e.textContent)===norm(t))matches.push(e);}" & _
        "for(const e of r.querySelectorAll('*')){if(e.shadowRoot)walk(e.shadowRoot);}};" & _
        "walk(document);const visible=matches.filter(vis);" & _
        "if(visible.length===1)return visible[0];" & _
        "if(visible.length>1)return 'A|'+matches.length+'|'+visible.length;" & _
        "if(matches.length>0)return 'H|'+matches.length+'|0';" & _
        "return 'N|0|0';}"

    args.Add NewLocalValue("string", optionText)
    If IsRealmRoutedContext(targetCtx) Then
        targetDic.Add "realm", RequireRoutedRealmId(targetCtx, "script.callFunction")
    Else
        targetDic.Add "context", targetCtx
    End If

    params.Add "functionDeclaration", functionDeclaration
    params.Add "arguments", args
    params.Add "target", targetDic
    params.Add "awaitPromise", False

    Dim rawRes As String
    rawRes = ExecuteBiDiCommand("script.callFunction", params, True, True, True, _
                                (targetCtx = m_mainContextId), ResolveTransportTimeout(5000))

    Dim json As Object
    Set json = ValidateProtocolResponse(rawRes, "script.callFunction")

    Dim resultType As String
    resultType = LCase$(GetPathString(json, "result.result.type"))

    If resultType = "node" Then
        Dim sid As String
        sid = RequirePathString( _
            json, "result.result.sharedId", ERR_BIDI_PROTOCOL, _
            "BiDi:TryResolveUniqueVisibleRoleOptionDeepOnce", _
            "Deep role-option resolver returned a node without sharedId.")

        state = "unique"
        candidateCount = 1
        visibleCount = 1
        TryResolveUniqueVisibleRoleOptionDeepOnce = sid
        Exit Function
    End If

    If resultType <> "string" Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryResolveUniqueVisibleRoleOptionDeepOnce", _
                  "Deep role-option resolver returned unexpected remote value type: " & resultType
    End If

    Dim token As String
    token = GetPathString(json, "result.result.value")

    Dim parts() As String
    parts = Split(token, "|")
    If UBound(parts) <> 2 Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryResolveUniqueVisibleRoleOptionDeepOnce", _
                  "Deep role-option resolver returned an invalid status token: " & token
    End If

    If Not IsNumeric(parts(1)) Or Not IsNumeric(parts(2)) Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryResolveUniqueVisibleRoleOptionDeepOnce", _
                  "Deep role-option resolver returned invalid counts: " & token
    End If

    candidateCount = CLng(parts(1))
    visibleCount = CLng(parts(2))

    Select Case parts(0)
        Case "A"
            state = "ambiguous"
        Case "H"
            state = "hidden"
        Case "N"
            state = "notfound"
        Case Else
            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryResolveUniqueVisibleRoleOptionDeepOnce", _
                      "Deep role-option resolver returned an unknown status token: " & token
    End Select
End Function

Private Function ResolveUniqueVisibleRoleOptionByText(ByVal optionText As String, _
                                                       ByVal targetCtx As String, _
                                                       ByVal searchTimeoutMs As Long, _
                                                       ByVal callerName As String) As String
    If Len(optionText) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "DropdownOptionTextEmpty: option text must not be empty."
    End If
    If InStr(optionText, Chr$(0)) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Dropdown option text contains null byte (Chr$(0)). Sanitize input before calling."
    End If

    Dim isImmediate As Boolean: isImmediate = (searchTimeoutMs <= 0)
    Dim vTimeoutMs As Long
    If isImmediate Then
        vTimeoutMs = 0
    Else
        vTimeoutMs = SanitizeMs(searchTimeoutMs, "searchTimeoutMs", 10000)
    End If

    Dim startTick As Currency: startTick = socket_.NowTicks()
    Dim lastState As String
    Dim lastCandidateCount As Long
    Dim lastVisibleCount As Long

    Do
        Dim sid As String
        sid = TryResolveUniqueVisibleRoleOptionDeepOnce( _
            optionText, targetCtx, lastState, lastCandidateCount, lastVisibleCount)

        If Len(sid) > 0 Then
            ResolveUniqueVisibleRoleOptionByText = sid
            Exit Function
        End If

        If lastState = "ambiguous" Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                      "AmbiguousDropdownOption: exact normalized text matched " & _
                      CStr(lastVisibleCount) & " visible role=option elements across document/Shadow DOM. Text=" & optionText
        End If

        If isImmediate Then Exit Do
        WaitHeartbeat 100
        If IsTimeout(startTick, CDbl(vTimeoutMs)) Then Exit Do
    Loop

    If lastCandidateCount > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "DropdownOptionNotVisible: exact normalized text matched " & _
                  CStr(lastCandidateCount) & " role=option element(s) across document/Shadow DOM, but none was visible. Text=" & optionText
    End If

    Dim timeoutLabel As String
    If vTimeoutMs = 0 Then
        timeoutLabel = "0 (immediate)"
    Else
        timeoutLabel = CStr(vTimeoutMs)
    End If

    Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
              "DropdownOptionNotFound: no role=option with exact normalized text was found within " & _
              timeoutLabel & "ms across document/Shadow DOM. Text=" & optionText
End Function

Private Function ExecuteUniqueVisibleRoleOptionClick(ByVal targetCtx As String, _
                                                     ByVal optionText As String, _
                                                     ByVal searchTimeoutMs As Long, _
                                                     ByVal waitNetworkIdle As Boolean, _
                                                     ByVal maxTimeoutMs As Long, _
                                                     ByVal callerName As String) As String
    Dim staleRetryCount As Long

    Do
        Dim optionSharedId As String
        optionSharedId = ResolveUniqueVisibleRoleOptionByText( _
            optionText, targetCtx, searchTimeoutMs, callerName)

        Dim actionRes As String
        Dim actionErr As Long
        Dim actionErrSrc As String
        Dim actionErrDesc As String

        On Error Resume Next
        Err.Clear
        actionRes = ExecuteBaseAction( _
            targetCtx, "click", NewElementArgs(optionSharedId), waitNetworkIdle, _
            DEFAULT_IDLE_STABLE_MS, True, 0, maxTimeoutMs)
        actionErr = Err.Number
        actionErrSrc = Err.source
        actionErrDesc = Err.description
        On Error GoTo 0

        If actionErr = 0 Then
            ExecuteUniqueVisibleRoleOptionClick = actionRes
            Exit Function
        End If

        If Not IsStaleElementFailure(actionErr, actionErrSrc, actionErrDesc) Or _
           staleRetryCount >= DEFAULT_STALE_RETRIES Then
            Err.Raise actionErr, actionErrSrc, actionErrDesc
        End If

        staleRetryCount = staleRetryCount + 1
        If m_debugMode Then
            Debug.Print "BiDi: Dropdown option became stale. Re-resolving unique visible option " & _
                        staleRetryCount & "/" & DEFAULT_STALE_RETRIES & ": " & optionText
        End If
        WaitHeartbeat 100
    Loop
End Function

Private Function GetFindElementSharedIdByXPath(ByVal xpath As String, _
                                               ByVal searchTimeoutMs As Long, _
                                               ByVal targetCtx As String, _
                                               Optional ByVal preferVisible As Boolean = False) As String

    ' Test the original timeout before SanitizeMs; otherwise the exact-zero one-shot path
    ' would be converted to the minimum polling interval.
    Dim isImmediate As Boolean: isImmediate = (searchTimeoutMs <= 0)

    Dim vTimeoutMs As Long
    If isImmediate Then
        vTimeoutMs = 0
    Else
        vTimeoutMs = SanitizeMs(searchTimeoutMs, "searchTimeoutMs", 2000)
    End If

    Dim startTick As Currency: startTick = socket_.NowTicks()
    Dim strRes As String, json As Object, nodes As Collection
    Dim sid As String, attemptCount As Long
    Dim pendingTransient As String, lastLoggedTransient As String
    Dim initialUrl As String
    Dim initialUrlKnown As Boolean

    If Not isImmediate Then
        ' Best-effort baseline; a URL probe failure must not abort element polling.
        On Error Resume Next
        Err.Clear
        initialUrl = GetCurrentUrl(targetCtx, True)
        initialUrlKnown = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
    End If

    If m_debugMode Then
        Debug.Print "BiDi: Searching for [" & xpath & "] (Timeout: " & _
                    IIf(isImmediate, "Immediate", vTimeoutMs & "ms") & ")"
    End If

    Do
        attemptCount = attemptCount + 1

        If attemptCount Mod 5 = 0 Then
            Dim currentUrl As String
            Dim urlProbeSucceeded As Boolean
            Dim navigatedToBlank As Boolean

            currentUrl = vbNullString
            urlProbeSucceeded = False

            ' Best-effort navigation check; a transient context/realm loss must not
            ' turn into an element-search failure. Skip this check for this round.
            On Error Resume Next
            Err.Clear
            currentUrl = GetCurrentUrl(targetCtx, True)
            urlProbeSucceeded = (Err.Number = 0)
            Err.Clear
            On Error GoTo 0

            If urlProbeSucceeded Then
                navigatedToBlank = (initialUrlKnown And _
                                    InStr(1, currentUrl, "about:blank", vbTextCompare) > 0 And _
                                    InStr(1, initialUrl, "about:blank", vbTextCompare) = 0 And _
                                    StrComp(currentUrl, initialUrl, vbBinaryCompare) <> 0)
                If currentUrl = "" Or navigatedToBlank Then
                    If m_debugMode Then Debug.Print "BiDi: Aborting search. Target context navigated away."
                    Exit Do
                End If
            End If
        End If

        strRes = ExecuteBrowsingContextLocateNodes(xpath, targetCtx, True)
        If TryGetPollingResponse(strRes, "browsingContext.locateNodes", json, _
                                 pendingTransient, lastLoggedTransient) Then
            Set nodes = GetPathObject(json, "result.nodes")
            If Not nodes Is Nothing Then
                If nodes.Count > 0 Then
                    Dim pickIndex As Long: pickIndex = 1
                    If preferVisible And nodes.Count > 1 Then
                        pickIndex = PickFirstVisibleNodeIndex(nodes, targetCtx, xpath)
                    End If
                    If nodes(pickIndex).Exists("sharedId") Then
                        sid = CStr(nodes(pickIndex)("sharedId"))
                        GetFindElementSharedIdByXPath = sid
                        Exit Function
                    End If
                End If
            End If
        End If

        If isImmediate Then Exit Do
        WaitHeartbeat 500
        If IsTimeout(startTick, CDbl(vTimeoutMs)) Then Exit Do
    Loop

    RaiseIfPollingEndedOnProtocolError "browsingContext.locateNodes", pendingTransient
    GetFindElementSharedIdByXPath = ""
End Function

' Returns the 1-based index of the first visible node among the first MAX candidates.
' Falls back to 1 (document order) when none is visible or the probe fails.
Private Function PickFirstVisibleNodeIndex(ByVal nodes As Collection, _
                                           ByVal targetCtx As String, _
                                           ByVal xpath As String) As Long
    Const MAX_CANDIDATES As Long = 50
    PickFirstVisibleNodeIndex = 1

    Dim map() As Long: ReDim map(1 To MAX_CANDIDATES)
    Dim args As New Collection
    Dim n As Long, i As Long
    For i = 1 To nodes.Count
        If n >= MAX_CANDIDATES Then Exit For
        If nodes(i).Exists("sharedId") Then
            n = n + 1
            map(n) = i
            args.Add NewElementReference(CStr(nodes(i)("sharedId")))
        End If
    Next i
    If n < 2 Then Exit Function

    Dim rawRes As String, cleanValue As Variant
    Dim probeErr As Long, probeDesc As String
    On Error Resume Next
    Err.Clear
    rawRes = CallScript(VisibleMatchIndexJs(), args, targetCtx, True, False, 5000, _
                        Silent:=True, allowAmbiguousRetry:=True)
    If Err.Number = 0 Then Assign cleanValue, GetCleanResult(rawRes)
    probeErr = Err.Number: probeDesc = Err.description
    Err.Clear
    On Error GoTo 0

    If probeErr <> 0 Then
        If m_debugMode Then Debug.Print "BiDi: visible-match probe failed; using document order. " & probeDesc
        Exit Function
    End If
    If IsEmpty(cleanValue) Or IsNull(cleanValue) Or IsObject(cleanValue) Then Exit Function

    Dim verdict As String: verdict = CStr(cleanValue)
    If Left$(verdict, 2) <> "v=" Then Exit Function
    Dim k As Long: k = CLng(val(Mid$(verdict, 3)))
    If k < 1 Or k > n Then Exit Function

    PickFirstVisibleNodeIndex = map(k)
    If map(k) <> 1 Then
        LogSignalLine "[LOCATE-PREFER-VISIBLE] matched=" & nodes.Count & " | checked=" & n & _
                      " | chose=" & map(k) & " | xpath=" & xpath
    End If
End Function

' Visible = connected, has a non-empty box, computed visibility is visible, and no flat-tree
' [inert] ancestor (the walk crosses slots and ShadowRoot hosts).
' Opacity is ignored: opacity-0 inputs are common legitimate click targets.
' Shared by the XPath and Shadow XPath resolvers so both use one definition.
Private Function VisiblePredicateJs() As String
    Dim js As String
    js = "const vis=e=>{if(!e||!e.isConnected||!e.getClientRects().length)return false;"
    js = js & "const r=e.getBoundingClientRect();if(!(r.width>0||r.height>0))return false;"
    js = js & "if(getComputedStyle(e).visibility!=='visible')return false;"
    js = js & "const inertInclusive=n=>{const seen=new Set();let q=n;while(q&&!seen.has(q)){seen.add(q);"
    js = js & "if(q.nodeType===1&&q.hasAttribute&&q.hasAttribute('inert'))return true;"
    js = js & "if(q.assignedSlot){q=q.assignedSlot;continue;}if(q.parentElement){q=q.parentElement;continue;}"
    js = js & "const rt=q.getRootNode?q.getRootNode():null;q=(rt&&rt.host)?rt.host:null;}return false;};"
    js = js & "return !inertInclusive(e);};"
    VisiblePredicateJs = js
End Function

Private Function VisibleMatchIndexJs() As String
    Dim js As String
    js = VisiblePredicateJs()
    js = js & "const a=arguments;for(let i=0;i<a.length;i++){if(vis(a[i]))return 'v='+(i+1);}return 'v=0';"
    VisibleMatchIndexJs = js
End Function

' Interactive actions prefer a visible match; readers and file inputs keep document order.
Private Function PrefersVisibleTarget(ByVal actionKey As String) As Boolean
    If m_noVisibleMatchPreference Then Exit Function
    Select Case LCase$(actionKey)
        Case "click", "focus_click", "input", "input_keys", "select", "select_text"
            PrefersVisibleTarget = True
    End Select
End Function

Public Function GetCurrentUrl(Optional ByVal contextId As String = "", _
                              Optional ByVal Silent As Boolean = False) As String
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    
    Dim strRes As String: strRes = CallScript("return window.location.href;", Nothing, targetCtx, False, False, 10000, _
                                             Silent:=Silent, allowAmbiguousRetry:=True)
    
    GetCurrentUrl = CStr(GetCleanResult(strRes))
End Function

Public Function ExecuteWebExtensionInstall(ByVal extensionPath As String) As String
    Dim params As New Dictionary, extData As New Dictionary
    extData.Add "type", "path"
    extData.Add "path", extensionPath
    params.Add "extensionData", extData
    Dim strRes As String
    strRes = ExecuteBiDiCommand("webExtension.install", params, allowAmbiguousRetry:=False)
    ValidateProtocolResponse strRes, "webExtension.install"
    ExecuteWebExtensionInstall = strRes
End Function

Private Sub ResolveElementActionSpec(ByVal actionType As BiDiElementAction, _
                                     ByRef actionKey As String, _
                                     ByRef requiresValue As Boolean, _
                                     ByRef defaultWaitNetworkIdle As Boolean)
    actionKey = vbNullString
    requiresValue = False
    defaultWaitNetworkIdle = False

    Select Case actionType
        Case ElementActionClick
            actionKey = "click"
            defaultWaitNetworkIdle = True
        Case ElementActionInput
            actionKey = "input"
            requiresValue = True
            defaultWaitNetworkIdle = True
        Case ElementActionInputKeys
            actionKey = "input_keys"
            requiresValue = True
            defaultWaitNetworkIdle = True
        Case ElementActionSelect
            actionKey = "select"
            requiresValue = True
            defaultWaitNetworkIdle = True
        Case ElementActionSelectText
            actionKey = "select_text"
            requiresValue = True
            defaultWaitNetworkIdle = True
        Case ElementActionGetText
            actionKey = "get_text"
        Case ElementActionGetRawText
            actionKey = "get_raw_text"
        Case ElementActionGetAttribute
            actionKey = "get_attribute"
            requiresValue = True
        Case ElementActionGetProperty
            actionKey = "get_property"
            requiresValue = True
        Case ElementActionGetOuterHtml
            actionKey = "get_outer_html"
        Case ElementActionVisibilityCheck
            actionKey = "visibility_check"
        Case Else
            Err.Raise ERR_ACTION_FAILED, "BiDi:ResolveElementActionSpec", _
                      "Unsupported element action value: " & CStr(actionType)
    End Select
End Sub

Private Function ExecuteElementActionCore(ByVal locatorKind As ElementLocatorKind, _
                                          ByVal locator As Variant, _
                                          ByVal actionType As BiDiElementAction, _
                                          ByVal hasValue As Boolean, _
                                          ByVal Value As Variant, _
                                          ByVal searchTimeoutMs As Long, _
                                          ByVal hasWaitNetworkIdle As Boolean, _
                                          ByVal waitNetworkIdleValue As Boolean, _
                                          ByVal minStableMs As Long, _
                                          ByVal maxTimeoutMs As Long, _
                                          ByVal checkUrl As Boolean, _
                                          ByVal contextId As String, _
                                          ByVal callerName As String, _
                                          Optional ByVal returnRaw As Boolean = False) As Variant
    Dim actionKey As String
    Dim requiresValue As Boolean
    Dim defaultWaitNetworkIdle As Boolean
    ResolveElementActionSpec actionType, actionKey, requiresValue, defaultWaitNetworkIdle

    If requiresValue Then
        If Not hasValue Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                      "Action '" & actionKey & "' requires a value argument."
        End If
    ElseIf hasValue Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Action '" & actionKey & "' does not accept a value argument."
    End If

    If actionType = ElementActionGetAttribute Then
        ValidateDomMemberName CStr(Value), "attributeName", callerName
    ElseIf actionType = ElementActionGetProperty Then
        ValidateDomMemberName CStr(Value), "propertyName", callerName
    End If

    Dim shouldWaitNetworkIdle As Boolean
    If hasWaitNetworkIdle Then
        shouldWaitNetworkIdle = waitNetworkIdleValue
    Else
        shouldWaitNetworkIdle = defaultWaitNetworkIdle
    End If

    If checkUrl And actionType <> ElementActionClick Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "checkUrl is supported only for ElementActionClick."
    End If

    Dim targetCtx As String
    targetCtx = ResolveTargetContext(contextId)

    Dim elementRequired As Boolean
    elementRequired = (actionType <> ElementActionVisibilityCheck)

    Dim sid As String
    sid = ResolveElementSharedId( _
        locatorKind, locator, targetCtx, searchTimeoutMs, callerName, elementRequired, _
        PrefersVisibleTarget(actionKey))

    If Len(sid) = 0 Then
        ExecuteElementActionCore = False
        Exit Function
    End If

    Dim args As Collection
    If requiresValue Then
        Set args = NewElementArgs(sid, CStr(Value))
    Else
        Set args = NewElementArgs(sid)
    End If

    Dim rawResult As String
    rawResult = ExecuteBaseAction( _
        targetCtx, actionKey, args, shouldWaitNetworkIdle, minStableMs, True, _
        DEFAULT_STALE_RETRIES, maxTimeoutMs, checkUrl, locatorKind, locator, _
        searchTimeoutMs, callerName)

    If returnRaw Then
        ExecuteElementActionCore = rawResult
        Exit Function
    End If

    Dim cleanResult As Variant
    cleanResult = GetCleanResult(rawResult)

    Select Case actionType
        Case ElementActionGetText, ElementActionGetRawText
            ExecuteElementActionCore = RequireStringResult( _
                cleanResult, callerName, "text")
        Case ElementActionGetAttribute
            ExecuteElementActionCore = RequireScalarResult( _
                cleanResult, callerName, _
                "The attribute result was not a scalar value or Null.")
        Case ElementActionGetProperty
            ExecuteElementActionCore = RequireScalarResult( _
                cleanResult, callerName, _
                "The property result was not a supported scalar value or Null.")
        Case ElementActionGetOuterHtml
            ExecuteElementActionCore = RequireStringResult( _
                cleanResult, callerName, "outerHTML")
        Case ElementActionVisibilityCheck
            ExecuteElementActionCore = RequireBooleanResult( _
                cleanResult, callerName, "visibility")
        Case Else
            ExecuteElementActionCore = cleanResult
    End Select
End Function

Private Sub ValidateShadowUnlockerRequirement(ByVal requireUnlocker As Boolean, _
                                                   ByVal callerName As String)
    If requireUnlocker And Not m_shadowUnlockerRegistered Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:" & callerName, _
            "Shadow Unlocker is not registered for this session. Reconnect with " & _
            "requireShadowUnlocker:=True, or verify script.addPreloadScript support."
    End If
End Sub

Private Sub ReraiseShadowPublicError(ByVal errorNumber As Long, _
                                     ByVal errorSource As String, _
                                     ByVal errorDescription As String, _
                                     ByVal callerName As String)
    If Not m_shadowUnlockerRegistered And _
       InStr(1, errorDescription, "Shadow element not found", vbTextCompare) > 0 Then
        errorDescription = errorDescription & vbCrLf & _
            "Diagnostic: Shadow Unlocker is not registered. The target may be inside a " & _
            "closed shadow root. Open shadow roots remain accessible without the Unlocker."
    End If

    If Len(errorSource) = 0 Then errorSource = "BiDi:" & callerName
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

' searchShadow helpers: locator-kind selection and Shadow download triggers.
' Maps searchShadow to a locator kind and validates Shadow-only options.
' locator is omitted by callers whose plain Array has another meaning (Downloads).
Private Function SelectElementLocatorKind(ByVal searchShadow As Boolean, _
                                          ByVal requireUnlocker As Boolean, _
                                          ByVal callerName As String, _
                                          Optional ByVal locator As Variant) As ElementLocatorKind
    If searchShadow Then
        ValidateShadowUnlockerRequirement requireUnlocker, callerName
        SelectElementLocatorKind = ElementLocatorShadowXPath
        Exit Function
    End If

    If requireUnlocker Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "requireUnlocker requires searchShadow:=True."
    End If
    If Not IsMissing(locator) Then
        If IsArray(locator) Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                      "An XPath scope chain (Array) requires searchShadow:=True."
        End If
    End If
    SelectElementLocatorKind = ElementLocatorXPath
End Function

' Shadow searches add the Unlocker diagnostic; XPath errors pass through unchanged.
Private Sub ReraiseElementLocatorError(ByVal locatorKind As ElementLocatorKind, _
                                       ByVal errorNumber As Long, _
                                       ByVal errorSource As String, _
                                       ByVal errorDescription As String, _
                                       ByVal callerName As String)
    If locatorKind = ElementLocatorShadowXPath Then
        ReraiseShadowPublicError errorNumber, errorSource, errorDescription, callerName
    Else
        If Len(errorSource) = 0 Then errorSource = "BiDi:" & callerName
        Err.Raise errorNumber, errorSource, errorDescription
    End If
End Sub

' Shadow download triggers: items are String or Variant array (scope chain).
' XPath contract checks stay in BuildShadowXPathArg.
Private Function NormalizeShadowDownloadTriggers(ByVal triggers As Variant, _
                                                 ByVal methodName As String) As Collection
    Dim result As New Collection
    Dim Item As Variant
    Dim i As Long

    On Error GoTo InvalidInput

    If IsObject(triggers) Then
        If TypeName(triggers) <> "Collection" Then GoTo InvalidInput
        For Each Item In triggers
            AddShadowDownloadTrigger result, Item
        Next Item
    ElseIf IsArray(triggers) Then
        For i = LBound(triggers) To UBound(triggers)
            AddShadowDownloadTrigger result, triggers(i)
        Next i
    Else
        AddShadowDownloadTrigger result, triggers
    End If

    If result.Count = 0 Then GoTo InvalidInput
    Set NormalizeShadowDownloadTriggers = result
    Exit Function

InvalidInput:
    Err.Raise ERR_ACTION_FAILED, "BiDi:" & methodName, _
              "With searchShadow:=True, triggerXpaths must be a non-empty XPath String, or a Variant " & _
              "array / Collection whose items are non-empty XPath Strings or non-empty arrays of " & _
              "XPath Strings (scope chain)."
End Function

' Raises on invalid input; the caller maps every error to one message.
Private Sub AddShadowDownloadTrigger(ByVal result As Collection, ByVal Item As Variant)
    Dim s As String

    If IsObject(Item) Or IsNull(Item) Or IsEmpty(Item) Then Err.Raise ERR_ACTION_FAILED

    If IsArray(Item) Then
        Dim chain() As Variant
        Dim lb As Long, ub As Long, i As Long
        lb = LBound(Item): ub = UBound(Item)
        If ub < lb Then Err.Raise ERR_ACTION_FAILED
        ReDim chain(0 To ub - lb)
        For i = lb To ub
            If IsObject(Item(i)) Or IsNull(Item(i)) Or IsArray(Item(i)) Then Err.Raise ERR_ACTION_FAILED
            s = Trim$(CStr(Item(i)))
            If Len(s) = 0 Then Err.Raise ERR_ACTION_FAILED
            chain(i - lb) = s
        Next i
        result.Add chain
    Else
        s = Trim$(CStr(Item))
        If Len(s) = 0 Then Err.Raise ERR_ACTION_FAILED
        result.Add s
    End If
End Sub

' Basic element operations use BiDiElementAction for both XPath and Shadow locators.
' Executes a basic element action against an XPath locator.
Public Function ExecuteElementAction(ByVal xpath As Variant, _
                                     ByVal actionType As BiDiElementAction, _
                                     Optional ByVal Value As Variant, _
                                     Optional ByVal searchTimeoutMs As Long = 10000, _
                                     Optional ByVal waitNetworkIdle As Variant, _
                                     Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                     Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                     Optional ByVal contextId As String = "", _
                                     Optional ByVal checkUrl As Boolean = False, _
                                     Optional ByVal searchShadow As Boolean = False, _
                                     Optional ByVal requireUnlocker As Boolean = False) As Variant
    Const METHOD_NAME As String = "ExecuteElementAction"
    Dim kind As ElementLocatorKind
    On Error GoTo failed
    kind = SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)

    Dim hasValue As Boolean
    Dim actionValue As Variant
    hasValue = Not IsMissing(Value)
    If hasValue Then actionValue = Value

    Dim hasWaitOverride As Boolean
    Dim waitValue As Boolean
    hasWaitOverride = Not IsMissing(waitNetworkIdle)
    If hasWaitOverride Then
        If VarType(waitNetworkIdle) <> vbBoolean Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
                      "waitNetworkIdle must be Boolean."
        End If
        waitValue = CBool(waitNetworkIdle)
    End If

    Dim result As Variant
    result = ExecuteElementActionCore( _
        kind, xpath, actionType, hasValue, actionValue, searchTimeoutMs, _
        hasWaitOverride, waitValue, minStableMs, maxTimeoutMs, checkUrl, contextId, _
        METHOD_NAME)
    If IsObject(result) Then
        Set ExecuteElementAction = result
    Else
        ExecuteElementAction = result
    End If
    Exit Function

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    ReraiseElementLocatorError kind, errorNumber, errorSource, errorDescription, METHOD_NAME
End Function

' ===== Shadow DOM element resolution (XPath) =====
' One script.callFunction walks the document and every open (or Unlocker-exposed) ShadowRoot
' recursively; inside each root the caller's XPath is evaluated natively. A ShadowRoot cannot be
' an XPath context node, so the per-root matcher evaluates '..' + xpath from the root's first
' child (the parent step lands on the ShadowRoot). An Array chains scopes: each next XPath is
' searched from the previous match's ShadowRoot, or from the element itself when it has none.
' Contract: each XPath must be one location path starting with '/'. Top-level unions ('|') and
' expressions starting with '(' are rejected. Only element nodes are returned. Shallower roots
' win; ancestor:: stops at the ShadowRoot; string values do not include slot-assigned text.

Private Function NormalizeShadowXPath(ByVal xpath As String, _
                                      ByVal callerName As String) As String
    Dim s As String: s = Trim$(xpath)

    If Len(s) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow XPath path contains an empty XPath."
    End If

    If InStr(s, Chr$(0)) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow XPath contains a null byte."
    End If

    If Left$(s, 1) <> "/" Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow XPath must be a single location path starting with '/' " & _
                  "(e.g. //button[@id='save']). Got: " & s
    End If

    Dim i As Long, ch As String, quoteCh As String, depth As Long
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Len(quoteCh) > 0 Then
            If ch = quoteCh Then quoteCh = vbNullString
        Else
            Select Case ch
                Case "'", """"
                    quoteCh = ch
                Case "[", "("
                    depth = depth + 1
                Case "]", ")"
                    depth = depth - 1
                Case "|"
                    If depth = 0 Then
                        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                                  "Top-level union '|' is not supported in Shadow XPath. " & _
                                  "Call once per path instead. Got: " & s
                    End If
            End Select
        End If
    Next i

    NormalizeShadowXPath = s
End Function

Private Function BuildShadowXPathArg(ByVal xpaths As Variant, _
                                     ByVal callerName As String) As Dictionary
    Dim values As New Collection
    Dim i As Long

    If IsArray(xpaths) Then
        For i = LBound(xpaths) To UBound(xpaths)
            values.Add NewLocalValue("string", NormalizeShadowXPath(CStr(xpaths(i)), callerName))
        Next i
    ElseIf VarType(xpaths) = vbString Then
        values.Add NewLocalValue("string", NormalizeShadowXPath(CStr(xpaths), callerName))
    Else
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow XPath locator must be a String or an array of Strings."
    End If

    If values.Count = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow XPath path must contain at least one XPath."
    End If

    Dim arg As New Dictionary
    arg.Add "type", "array"
    arg.Add "value", values
    Set BuildShadowXPathArg = arg
End Function

Private Function ShadowXPathLocatorSummary(ByVal xpaths As Variant) As String
    Dim i As Long, s As String
    If IsArray(xpaths) Then
        For i = LBound(xpaths) To UBound(xpaths)
            If Len(s) > 0 Then s = s & " >> "
            s = s & CStr(xpaths(i))
        Next i
    Else
        s = CStr(xpaths)
    End If
    ShadowXPathLocatorSummary = s
End Function

Private Function TryResolveShadowElementSharedIdOnce(ByVal xpathArg As Dictionary, _
                                                     ByVal targetCtx As String, _
                                                     Optional ByVal preferVisible As Boolean = False, _
                                                     Optional ByVal locatorSummary As String = "") As String
    Dim params As New Dictionary
    Dim targetDic As New Dictionary
    Dim args As New Collection
    Dim functionDeclaration As String

    ' Node references must bypass CallScript because the Safety Shell JSON-stringifies results.
    ' Root kinds: Document(9) -> xpath as-is / ShadowRoot(11) -> '..'+xpath from firstChild /
    ' Element (array chain without shadowRoot) -> '.'+xpath.
    functionDeclaration = "function(xps){" & _
        "const ev=(x,c)=>{const n=document.evaluate(x,c,null,9,null).singleNodeValue;return n&&n.nodeType===1?n:null;};" & _
        "const m=(r,x)=>{if(r.nodeType===9)return ev(x,r);" & _
        "if(r.nodeType===11){const f=r.firstChild;return f?ev('..'+x,f):null;}return ev('.'+x,r);};" & _
        "const fd=(r,x)=>{let n=m(r,x);if(n)return n;" & _
        "for(const c of r.querySelectorAll('*')){if(c.shadowRoot){n=fd(c.shadowRoot,x);if(n)return n;}}return null;};" & _
        "let el=document;for(const x of xps){el=fd(el.shadowRoot||el,String(x));if(!el)return null;}return el;}"

    ' preferVisible: intermediate steps resolve hosts exactly as above. The final step lists
    ' candidates in the same traversal order (a root contributes only when its first match is
    ' an element, as fd does), so the no-visible fallback is the node fd would return.
    ' Returns [node, matched, checked, chosen].
    If preferVisible Then
        Dim pv As String
        pv = "function(xps){" & VisiblePredicateJs()
        pv = pv & "const ev=(x,c)=>{const n=document.evaluate(x,c,null,9,null).singleNodeValue;return n&&n.nodeType===1?n:null;};"
        pv = pv & "const m=(r,x)=>{if(r.nodeType===9)return ev(x,r);"
        pv = pv & "if(r.nodeType===11){const f=r.firstChild;return f?ev('..'+x,f):null;}return ev('.'+x,r);};"
        pv = pv & "const fd=(r,x)=>{let n=m(r,x);if(n)return n;"
        pv = pv & "for(const c of r.querySelectorAll('*')){if(c.shadowRoot){n=fd(c.shadowRoot,x);if(n)return n;}}return null;};"
        pv = pv & "const ea=(x,c)=>{const s=document.evaluate(x,c,null,7,null);const o=[];"
        pv = pv & "if(!s.snapshotLength||s.snapshotItem(0).nodeType!==1)return o;"
        pv = pv & "for(let i=0;i<s.snapshotLength;i++){const n=s.snapshotItem(i);if(n.nodeType===1)o.push(n);}return o;};"
        pv = pv & "const ma=(r,x)=>{if(r.nodeType===9)return ea(x,r);"
        pv = pv & "if(r.nodeType===11){const f=r.firstChild;return f?ea('..'+x,f):[];}return ea('.'+x,r);};"
        pv = pv & "const fa=(r,x,o)=>{o.push(...ma(r,x));"
        pv = pv & "for(const c of r.querySelectorAll('*')){if(c.shadowRoot)fa(c.shadowRoot,x,o);}return o;};"
        pv = pv & "let el=document;for(let i=0;i<xps.length;i++){const x=String(xps[i]);"
        pv = pv & "if(i===xps.length-1){const all=fa(el.shadowRoot||el,x,[]);if(!all.length)return null;"
        pv = pv & "const n=Math.min(all.length,50);let k=1;for(let j=0;j<n;j++){if(vis(all[j])){k=j+1;break;}}"
        pv = pv & "return [all[k-1],all.length,n,k];}"
        pv = pv & "el=fd(el.shadowRoot||el,x);if(!el)return null;}return null;}"
        functionDeclaration = pv
    End If

    args.Add xpathArg
    If IsRealmRoutedContext(targetCtx) Then
        targetDic.Add "realm", RequireRoutedRealmId(targetCtx, "script.callFunction")
    Else
        targetDic.Add "context", targetCtx
    End If

    params.Add "functionDeclaration", functionDeclaration
    params.Add "arguments", args
    params.Add "target", targetDic
    params.Add "awaitPromise", False

    Dim rawRes As String
    rawRes = ExecuteBiDiCommand("script.callFunction", params, True, True, True, _
                                (targetCtx = m_mainContextId), ResolveTransportTimeout(5000))

    ' Invalid XPath syntax surfaces here as ERR_JS_EXCEPTION (no polling retry).
    Dim json As Object
    Set json = ValidateProtocolResponse(rawRes, "script.callFunction")

    Dim resultType As String
    resultType = LCase$(GetPathString(json, "result.result.type"))

    If resultType = "null" Or resultType = "undefined" Then Exit Function

    If preferVisible And resultType = "array" Then
        TryResolveShadowElementSharedIdOnce = ReadShadowVisiblePick(json, locatorSummary)
        Exit Function
    End If

    If resultType <> "node" Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryResolveShadowElementSharedIdOnce", _
                  "Shadow resolver returned unexpected remote value type: " & resultType
    End If

    TryResolveShadowElementSharedIdOnce = RequirePathString( _
        json, "result.result.sharedId", ERR_BIDI_PROTOCOL, _
        "BiDi:TryResolveShadowElementSharedIdOnce", _
        "Shadow resolver returned a node without sharedId.")
End Function

' Reads [node, matched, checked, chosen] from the visible-aware Shadow resolver.
Private Function ReadShadowVisiblePick(ByVal json As Object, ByVal locatorSummary As String) As String
    Const src As String = "BiDi:TryResolveShadowElementSharedIdOnce"
    Dim items As Object
    Set items = GetPathObject(json, "result.result.value")
    If items Is Nothing Then Err.Raise ERR_BIDI_PROTOCOL, src, "Shadow resolver returned an empty pick."
    If items.Count <> 4 Then Err.Raise ERR_BIDI_PROTOCOL, src, "Shadow resolver pick has an unexpected length."

    Dim nodeItem As Object: Set nodeItem = items(1)
    If LCase$(CStr(nodeItem("type"))) <> "node" Or Not nodeItem.Exists("sharedId") Then
        Err.Raise ERR_BIDI_PROTOCOL, src, "Shadow resolver pick did not return a node with sharedId."
    End If

    Dim chosen As Long: chosen = CLng(items(4)("value"))
    If chosen <> 1 Then
        LogSignalLine "[LOCATE-PREFER-VISIBLE] matched=" & CLng(items(2)("value")) & _
                      " | checked=" & CLng(items(3)("value")) & " | chose=" & chosen & _
                      " | xpath=" & locatorSummary & " | shadow=1"
    End If
    ReadShadowVisiblePick = CStr(nodeItem("sharedId"))
End Function

Private Function ResolveShadowElementSharedId(ByVal xpaths As Variant, _
                                              ByVal targetCtx As String, _
                                              ByVal searchTimeoutMs As Long, _
                                              ByVal callerName As String, _
                                              Optional ByVal required As Boolean = True, _
                                              Optional ByVal preferVisible As Boolean = False) As String
    ' Validate once before polling so contract errors are not retried.
    Dim xpathArg As Dictionary
    Set xpathArg = BuildShadowXPathArg(xpaths, callerName)

    ' Only exact 0 is immediate; negatives use the default, matching XPath.
    Dim isImmediate As Boolean
    isImmediate = (searchTimeoutMs = 0)

    Dim vTimeoutMs As Long
    If isImmediate Then
        vTimeoutMs = 0
    Else
        vTimeoutMs = SanitizeMs(searchTimeoutMs, "searchTimeoutMs", 5000)
    End If

    Dim locatorSummary As String
    If preferVisible Then locatorSummary = ShadowXPathLocatorSummary(xpaths)

    Dim startTick As Currency
    startTick = socket_.NowTicks()

    Do
        Dim sid As String
        sid = TryResolveShadowElementSharedIdOnce(xpathArg, targetCtx, preferVisible, locatorSummary)
        If Len(sid) > 0 Then
            ResolveShadowElementSharedId = sid
            Exit Function
        End If

        If isImmediate Then Exit Do
        WaitHeartbeat 100
        If IsTimeout(startTick, CDbl(vTimeoutMs)) Then Exit Do
    Loop

    If required Then
        Dim timeoutLabel As String
        If isImmediate Then
            timeoutLabel = "0 (immediate)"
        Else
            timeoutLabel = CStr(vTimeoutMs)
        End If
        ' Keep the "Shadow element not found" phrase: ReraiseShadowPublicError keys on it.
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow element not found within " & timeoutLabel & _
                  "ms for Shadow XPath: " & ShadowXPathLocatorSummary(xpaths)
    End If
End Function

' Feasibility probe for the current browser/page. Temporarily attaches a test host to the page,
' runs four XPath checks, removes the host, and returns a JSON string:
'   shadowRootAsContext      : ShadowRoot passed directly as context (observed: rejected:NotSupportedError)
'   parentStepIntoShadowRoot : '..//button' from the root's first child (MUST be "ok")
'   slotTextMatch            : string value through <slot> (observed: notmatched = known limit)
'   absolutePathScope        : unprefixed '//...' from inside shadow (observed on Edge 154: shadowTree)
Public Function ProbeShadowXPathSupport(Optional ByVal contextId As String = "") As String
    Dim js As String
    js = "const host=document.createElement('div');const out={};" & _
         "try{(document.body||document.documentElement).appendChild(host);" & _
         "const sr=host.attachShadow({mode:'open'});" & _
         "const w=document.createElement('div');const b=document.createElement('button');" & _
         "b.id='svba-xp-probe';b.textContent='Save';w.appendChild(b);sr.appendChild(w);" & _
         "const sp=document.createElement('span');sp.appendChild(document.createElement('slot'));sr.appendChild(sp);" & _
         "host.appendChild(document.createTextNode('SvbaLightText'));" & _
         "const ev=(x,c)=>document.evaluate(x,c,null,9,null).singleNodeValue;" & _
         "try{ev('.//button',sr);out.shadowRootAsContext='accepted';}" & _
         "catch(e){out.shadowRootAsContext='rejected:'+e.name;}" & _
         "try{const n=ev('..//button',sr.firstChild);out.parentStepIntoShadowRoot=(n===b)?'ok':'notfound';}" & _
         "catch(e){out.parentStepIntoShadowRoot='error:'+e.name;}" & _
         "try{const n=ev(""..//span[contains(.,'SvbaLightText')]"",sr.firstChild);out.slotTextMatch=n?'matched':'notmatched';}" & _
         "catch(e){out.slotTextMatch='error:'+e.name;}" & _
         "try{const n=ev(""//button[@id='svba-xp-probe']"",sr.firstChild);out.absolutePathScope=(n===b)?'shadowTree':'document';}" & _
         "catch(e){out.absolutePathScope='error:'+e.name;}" & _
         "out.userAgent=navigator.userAgent;" & _
         "}catch(e){out.setupError=e.name+': '+e.message;}finally{host.remove();}" & _
         "return JSON.stringify(out);"

    ProbeShadowXPathSupport = CStr(GetCleanResult(CallScript(js, Nothing, contextId)))
End Function
' ===== end Shadow DOM element resolution =====

' Lazy scrolling delegates only the scroll loop to JS; final quiescence remains the
' SPA-idle wait. The JS budget must stay below the Safety Shell timeout because a shell
' timeout stops waiting but does not cancel the browser task. Auto-reserve headroom to
' avoid an ambiguous still-running scroll.
Public Function ExecuteLazyLoadScroll(Optional ByVal scrollTimeoutMs As Long = 20000, _
                                      Optional ByVal waitNetworkIdle As Boolean = True, _
                                      Optional ByVal minStableMs As Long = DEFAULT_IDLE_STABLE_MS, _
                                      Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                      Optional ByVal scrollPollMs As Long = 800, _
                                      Optional ByVal contextId As String = "") As String

    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)

    Const MIN_POLL_MS As Long = 100
    Const MAX_POLL_MS As Long = 5000
    If scrollPollMs < MIN_POLL_MS Or scrollPollMs > MAX_POLL_MS Then
        Err.Raise ERR_ACTION_FAILED, "ExecuteLazyLoadScroll", _
                  "scrollPollMs must be between " & MIN_POLL_MS & " and " & MAX_POLL_MS & "ms. Got: " & scrollPollMs
    End If

    ' Keep scrollTimeoutMs strictly below maxTimeoutMs so the browser task can return before
    ' the Safety Shell stops waiting.
    Const SCROLL_SAFETY_MARGIN_MS As Long = 5000
    Dim vScrollTimeout As Long: vScrollTimeout = SanitizeMs(scrollTimeoutMs, "scrollTimeoutMs", 20000)
    Dim vMaxTimeout As Long:    vMaxTimeout = SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS)

    If vMaxTimeout <= vScrollTimeout + SCROLL_SAFETY_MARGIN_MS Then
        vMaxTimeout = vScrollTimeout + SCROLL_SAFETY_MARGIN_MS
        If m_debugMode Then _
            Debug.Print "[BiDi LazyScroll] maxTimeout auto-raised to " & vMaxTimeout & _
                        "ms to fit scroll budget (" & vScrollTimeout & "ms) + margin."
    End If

    Dim args As New Collection
    args.Add NewLocalValue("number", vScrollTimeout)
    args.Add NewLocalValue("number", scrollPollMs)

    ' awaitPromise must remain True because the scroll action is asynchronous.
    Dim scrollResult As String
    scrollResult = ExecuteBaseAction(targetCtx, "lazy_scroll", args, _
                                     waitNetworkIdle, minStableMs, True, _
                                     DEFAULT_STALE_RETRIES, vMaxTimeout)

    ' The JS result remains Boolean for compatibility. False now means the bounded scroll budget
    ' expired before two consecutive equal-height samples proved convergence. The action itself
    ' still completed normally; surface the distinction as an advisory diagnostic rather than an
    ' exception because infinite/virtualized feeds may be intentionally non-convergent.
    Dim convergenceValue As Variant
    convergenceValue = GetCleanResult(scrollResult)
    If Not IsEmpty(convergenceValue) Then
        If VarType(convergenceValue) = vbBoolean Then
            If Not CBool(convergenceValue) Then
                LogLazyScrollUnstableBestEffort targetCtx, vScrollTimeout, scrollPollMs
            End If
        End If
    End If

    ExecuteLazyLoadScroll = scrollResult
End Function

Private Function ExecuteBiDiCommand(ByVal method As String, _
                                     ByRef params As Dictionary, _
                                     Optional ByVal Silent As Boolean = False, _
                                     Optional ByVal allowAmbiguousRetry As Boolean = True, _
                                     Optional ByVal allowRecoveryRetry As Boolean = True, _
                                     Optional ByVal allowContextRetarget As Boolean = True, _
                                     Optional ByVal commandTimeoutMs As Long = 0) As String
    
    If socket_ Is Nothing Then Err.Raise 91, "ExecuteBiDiCommand", "Socket object is not set."

    Dim retryCount As Long
    Dim recoveryAttemptCount As Long
    Dim strRes As String
    Dim localErrNum As Long
    Dim localErrDesc As String
    
    Do While retryCount <= MAX_CONTEXT_RECOVERY_RETRIES
        
        ' Fail closed before sending on a lost or silently reconnected transport.
        AssertSessionContinuity "BiDi:ExecuteBiDiCommand:" & method

        ' INVARIANT: inside a wait segment every attempt, including retries, fits the remaining
        ' wait budget. Exhaustion before send is unambiguous: nothing was dispatched.
        Dim attemptTimeoutMs As Long: attemptTimeoutMs = commandTimeoutMs
        Dim budgetCapped As Boolean: budgetCapped = False
        If m_commandDeadlineMs > 0# Then
            Dim attemptBudgetMs As Long: attemptBudgetMs = RemainingCommandBudgetMs()
            If attemptBudgetMs <= 0 Then
                If localErrNum <> 0 Then
                    localErrDesc = WAIT_BUDGET_EXHAUSTED_TAG & " retry of " & method & " not sent | trigger=" & _
                                   localErrNum & " " & localErrDesc
                Else
                    localErrDesc = WAIT_BUDGET_EXHAUSTED_TAG & " " & method & " not sent"
                End If
                localErrNum = 604
                Exit Do
            End If
            If attemptTimeoutMs <= 0 Or attemptTimeoutMs > attemptBudgetMs Then
                attemptTimeoutMs = attemptBudgetMs
                budgetCapped = True
            End If
        End If

        On Error Resume Next
        strRes = socket_.SendCommand(method, params, Silent, attemptTimeoutMs)
        localErrNum = Err.Number: localErrDesc = Err.description
        On Error GoTo 0
        
        If localErrNum = 0 Then
            ' INVARIANT: "navigated or closed" becomes Context Lost only when recovery can retarget
            ' and resend safely. Otherwise the raw response reaches the existing transient,
            ' polling and ambiguous-dispatch classifiers unchanged.
            If IsContextLostError(strRes) Or _
               (allowContextRetarget And allowRecoveryRetry And allowAmbiguousRetry And _
                IsRecoverableNavigatedOrClosedResponse(strRes)) Then
                localErrNum = ERR_BIDI_PROTOCOL
                localErrDesc = "Environment desync (Context Lost) detected in response."
                Set m_validatedContexts = New Dictionary
            End If
            
            If localErrNum = 0 Then
                socket_.ClearInternalErrorCounter
                ExecuteBiDiCommand = strRes
                
                Exit Function
            End If
        End If

        If localErrNum = ERR_ACTION_FAILED Then Exit Do

        ' A response that exceeded the receive cap will not become smaller through context
        ' recovery/retry. Surface it immediately while preserving ambiguous-dispatch semantics.
        If localErrNum = 608 Then
            LogSignalLine "[TRANSPORT-OVERSIZE] " & socket_.LastTransportOversizeDiagnostic
            Exit Do
        End If

        ' The command-correlation ceiling protects Excel responsiveness; it is not a transport
        ' failure and recovery/replay would only duplicate or overlap a browser operation that may
        ' still be running. Surface it immediately even when the caller otherwise permits retries.
        If localErrNum = 604 And _
           InStr(1, localErrDesc, "CommandCorrelationTimeout:", vbBinaryCompare) > 0 Then
            LogSignalLine "[CORRELATION-TIMEOUT] method=" & method & _
                          " | requestedWaitMs=" & CStr(socket_.LastCommandRequestedWaitMs) & _
                          " | effectiveWaitMs=" & CStr(socket_.LastCommandEffectiveWaitMs) & _
                          " | capMs=" & CStr(socket_.MaxCommandCorrelationWaitMs)
            ' A silent peer is detected by the transport only after up to ~25s (WS Ping 15s +
            ' Pong 10s). For shorter waits, classify the timeout with one bounded probe.
            ' A budget-capped timeout is the wait deadline itself; probing would outlive it.
            If budgetCapped Then
                localErrDesc = WAIT_BUDGET_EXHAUSTED_TAG & " " & localErrDesc & _
                               " | PeerLiveness=not-probed(wait-budget)"
            Else
                Dim livenessMs As Long: livenessMs = PEER_LIVENESS_PROBE_MS
                If m_commandDeadlineMs > 0# Then
                    Dim livenessBudgetMs As Long: livenessBudgetMs = RemainingCommandBudgetMs()
                    If livenessBudgetMs < livenessMs Then livenessMs = livenessBudgetMs
                End If
                If livenessMs <= 0 Then
                    localErrDesc = localErrDesc & " | PeerLiveness=not-probed(wait-budget)"
                ElseIf m_boundConnectionGeneration = 0 Then
                    localErrDesc = localErrDesc & " | PeerLiveness=not-probed(unbound)"
                ElseIf CheckAlive(livenessMs) Then
                    localErrDesc = localErrDesc & " | PeerLiveness=responsive"
                Else
                    localErrDesc = localErrDesc & " | PeerLiveness=unresponsive"
                End If
            End If
            Exit Do
        End If

        ' Transport loss or a silent reconnect cannot be healed by context recovery/retry:
        ' the reconnected transport answers commands but no longer delivers subscribed events.
        Dim continuityReason As String
        If IsSessionContinuityLost(continuityReason) Then
            localErrDesc = "SessionContinuityLost: " & continuityReason & " | " & localErrDesc
            localErrNum = ERR_SESSION_CONTINUITY_LOST
            Exit Do
        End If

        ' Ambiguous outcomes for state-changing commands include 608, 604, 600, 601, 517, and
        ' context loss after dispatch. The browser may already have executed the action, so
        ' allowAmbiguousRetry=False must stop rather than risk a duplicate click/input/navigation.
        If Not allowAmbiguousRetry And _
           (IsAmbiguousOutcome(localErrNum) Or localErrNum = ERR_BIDI_PROTOCOL) Then Exit Do

        ' Deterministic pre-send rejections (606/607 guards, 9251 invalid UTF-16) cannot be
        ' healed by recovery.
        If localErrNum = 606 Or localErrNum = 607 Or localErrNum = 9251 Then Exit Do

        ' Commands bound to a specific disappearing context (notably close) disable recovery
        ' retry because the generic recovery path may retarget parameters to the surviving main
        ' context and act on the wrong tab.
        If Not allowRecoveryRetry Then Exit Do

        ' When main retargeting is forbidden, context loss is terminal: retrying the dead target
        ' and hijacking the main target are both incorrect.
        If Not allowContextRetarget And localErrNum = ERR_BIDI_PROTOCOL Then Exit Do

        If retryCount < MAX_CONTEXT_RECOVERY_RETRIES And Not m_isRecovering Then
            
            ' If auto-reconnect is enabled, recovery may continue for retry-safe commands even when
            ' the socket is currently down. Non-idempotent commands have already been stopped by the
            ' ambiguous-outcome guard.
            If Not socket_.IsConnected And Not socket_.AutoReconnect Then
                Debug.Print "BiDi [FATAL]: Socket down and auto-reconnect disabled. Aborting command retries."
                Exit Do
            End If

            Dim backoffMs As Long: backoffMs = 800 * (retryCount + 1)
            If m_commandDeadlineMs > 0# Then
                Dim recoveryBudgetMs As Long: recoveryBudgetMs = RemainingCommandBudgetMs()
                If recoveryBudgetMs <= 0 Then
                    localErrDesc = WAIT_BUDGET_EXHAUSTED_TAG & " no time for recovery | trigger=" & _
                                   localErrNum & " " & localErrDesc
                    localErrNum = 604
                    Exit Do
                End If
                If backoffMs > recoveryBudgetMs Then backoffMs = recoveryBudgetMs
            End If

            recoveryAttemptCount = recoveryAttemptCount + 1
            LogSignalLine "[RECOVERY] attempt=" & CStr(recoveryAttemptCount) & "/" & _
                          CStr(MAX_CONTEXT_RECOVERY_RETRIES) & " | method=" & method & _
                          " | trigger=" & CStr(localErrNum) & _
                          " | detail=" & CompactBodyDiagnostic(localErrDesc) & _
                          " | backoffMs=" & CStr(backoffMs)
            m_isRecovering = True

            ' F1: Wrapper recovery is a critical phase. Disable the communicator's guarded
            ' Office yields as well as using a non-Office backoff so callbacks cannot re-enter
            ' this wrapper while its context/retry state is transient. Restore the caller setting
            ' before releasing m_isRecovering, even when refresh fails.
            Dim recoveryErr As Long
            Dim recoveryErrDesc As String
            Dim recoverySavedAllowUiPump As Boolean
            recoverySavedAllowUiPump = socket_.AllowUiPump

            On Error Resume Next
            socket_.AllowUiPump = False
            WaitRecoveryBackoffNoOfficePump backoffMs
            recoveryErr = Err.Number
            recoveryErrDesc = Err.description
            Err.Clear

            If recoveryErr = 0 And m_commandDeadlineMs > 0# Then
                If RemainingCommandBudgetMs() <= 0 Then
                    recoveryErr = 604
                    recoveryErrDesc = WAIT_BUDGET_EXHAUSTED_TAG & " recovery backoff used the remaining budget"
                End If
            End If

            If recoveryErr = 0 And allowContextRetarget Then
                ' Explicit targets must not depend on the main binding.
                Call UpdateMainContextId(True, True) ' forceRefresh:=True, Silent:=True
                recoveryErr = Err.Number
                recoveryErrDesc = Err.description
                Err.Clear
            End If

            socket_.AllowUiPump = recoverySavedAllowUiPump
            Err.Clear
            On Error GoTo 0
            m_isRecovering = False

            If recoveryErr = 0 Then
                ' Retarget only when the caller explicitly permits main-context recovery.
                ' A failed transactional rewrite is terminal: retrying a partially retargeted
                ' command would be less safe than surfacing the recovery failure.
                If m_mainContextId <> "" And allowContextRetarget Then
                    If Not UpdateContextAndRealm(params, m_mainContextId) Then
                        retryCount = retryCount + 1
                        localErrNum = ERR_BIDI_PROTOCOL
                        localErrDesc = "Context recovery retarget failed; retry parameters were left unchanged."
                        Debug.Print "BiDi [RECOVERY FAIL]: " & localErrDesc
                        Exit Do
                    End If
                End If
                retryCount = retryCount + 1
            Else
                ' INVARIANT: continuity loss and wait-budget exhaustion during recovery replace the
                ' triggering error; neither may be reported as an ordinary recovery failure.
                If recoveryErr = ERR_SESSION_CONTINUITY_LOST Then
                    localErrDesc = recoveryErrDesc & " | trigger=" & localErrNum & " " & localErrDesc
                    localErrNum = ERR_SESSION_CONTINUITY_LOST
                ElseIf IsWaitBudgetExhaustedError(recoveryErr, recoveryErrDesc) Then
                    localErrDesc = WAIT_BUDGET_EXHAUSTED_TAG & " during recovery | trigger=" & _
                                   localErrNum & " " & localErrDesc
                    localErrNum = 604
                Else
                    Debug.Print "BiDi [RECOVERY FAIL]: " & recoveryErrDesc
                    If Len(recoveryErrDesc) > 0 Then
                        localErrDesc = localErrDesc & " | Recovery failed: " & recoveryErrDesc
                    End If
                End If
                Exit Do
            End If
        Else
            Exit Do
        End If
    Loop

    Err.Raise IIf(localErrNum = 0, ERR_ACTION_FAILED, localErrNum), _
              "BiDi:ExecuteBiDiCommand", _
              "Command '" & method & "' failed after " & recoveryAttemptCount & " recovery attempt(s). " & _
              "Last Error: " & localErrDesc
End Function

' Chromium reports a main-document navigation during an in-flight script.callFunction as
' [unknown error] "Inspected target navigated or closed" (measured). Exact phrase only.
Private Function IsRecoverableNavigatedOrClosedResponse(ByVal response As String) As Boolean
    If InStr(1, response, "navigated or closed", vbTextCompare) = 0 Then Exit Function

    On Error Resume Next
    Dim json As Object: Set json = WebJsonConverter.ParseJson(response)
    On Error GoTo 0
    If json Is Nothing Then Exit Function
    If Not (json.Exists("error") And json.Exists("message")) Then Exit Function

    If LCase$(CStr(json("error"))) <> "unknown error" Then Exit Function
    IsRecoverableNavigatedOrClosedResponse = _
        (InStr(1, LCase$(CStr(json("message"))), "inspected target navigated or closed", vbBinaryCompare) > 0)
End Function

Private Function IsContextLostError(ByVal response As String) As Boolean
    If InStr(1, response, """result"":", vbBinaryCompare) > 0 Then
        IsContextLostError = False
        Exit Function
    End If

    On Error Resume Next
    Dim json As Object: Set json = WebJsonConverter.ParseJson(response)
    On Error GoTo 0
    
    If json Is Nothing Then Exit Function
    
    If json.Exists("error") And json.Exists("message") Then
        Dim errType As String: errType = LCase(CStr(json("error")))
        Dim errMsg As String: errMsg = LCase(CStr(json("message")))
        
        Select Case errType
            Case "no such frame", "no such window", "unknown error"
                If InStr(errMsg, "context") > 0 Or InStr(errMsg, "gone") > 0 Or InStr(errMsg, "destroyed") > 0 Then
                    IsContextLostError = True
                    Exit Function
                End If
        End Select
    End If
End Function

Private Function UpdateContextAndRealmRecursive(ByVal node As Variant, _
                                                ByVal newCtx As String, _
                                                Optional ByVal newRealm As String = "", _
                                                Optional ByVal currentDepth As Long = 0) As Boolean
    Const MAX_RETARGET_RECURSION_DEPTH As Long = 32

    On Error GoTo ErrH

    ' Retarget parameters originate from JSON-like Dictionary/Collection graphs. Reject
    ' pathological depth before mutating deeper nodes so recovery cannot silently succeed
    ' with only part of a parameter graph rewritten.
    If currentDepth > MAX_RETARGET_RECURSION_DEPTH Then Exit Function

    If Not IsObject(node) Then
        UpdateContextAndRealmRecursive = True
        Exit Function
    End If

    If TypeName(node) = "Dictionary" Then
        Dim k As Variant
        For Each k In node.keys
            If StrComp(CStr(k), "context", vbTextCompare) = 0 Then
                node(k) = newCtx
            ElseIf StrComp(CStr(k), "realm", vbTextCompare) = 0 And Len(newRealm) > 0 Then
                node(k) = newRealm
            Else
                If Not UpdateContextAndRealmRecursive(node(k), newCtx, newRealm, currentDepth + 1) Then
                    Exit Function
                End If
            End If
        Next k
        UpdateContextAndRealmRecursive = True
        Exit Function
    End If

    If TypeName(node) = "Collection" Then
        Dim i As Long
        For i = 1 To node.Count
            If Not UpdateContextAndRealmRecursive(node(i), newCtx, newRealm, currentDepth + 1) Then
                Exit Function
            End If
        Next i
        UpdateContextAndRealmRecursive = True
        Exit Function
    End If

    ' JSON-compatible retarget graphs should contain only Dictionary/Collection objects.
    ' An unexpected object is a contract failure, not a successful no-op.
    UpdateContextAndRealmRecursive = False
    Exit Function

ErrH:
    UpdateContextAndRealmRecursive = False
End Function

Private Function UpdateContextAndRealm(ByRef params As Dictionary, ByVal newCtx As String) As Boolean
    On Error GoTo ErrorHandler

    Dim newRealm As String
    newRealm = GetScriptRealmId(newCtx, True, True) ' Silent:=True

    If newRealm = "" Then Exit Function

    ' Transactional retarget: never mutate the live retry parameters until the complete
    ' cloned JSON graph has been rewritten successfully. This prevents a child failure
    ' or recursion guard from leaving a mixed old/new context+realm graph for retry.
    Dim stagedJson As String
    stagedJson = WebJsonConverter.ConvertToJson(params)

    Dim stagedObj As Object
    Set stagedObj = WebJsonConverter.ParseJson(stagedJson)
    If stagedObj Is Nothing Then Exit Function
    If TypeName(stagedObj) <> "Dictionary" Then Exit Function

    Dim stagedNode As Variant
    Set stagedNode = stagedObj
    If Not UpdateContextAndRealmRecursive(stagedNode, newCtx, newRealm, 0) Then Exit Function

    Dim stagedParams As Dictionary
    Set stagedParams = stagedObj
    Set params = stagedParams
    UpdateContextAndRealm = True
    Exit Function

ErrorHandler:
    UpdateContextAndRealm = False
End Function

Private Sub ResetVolatileContextState()
    ResetNavigationHttpCaptureState

    m_cdpSessionId = ""

    Set m_cachedRealmIds = New Dictionary
    Set m_validatedContexts = New Dictionary
    Set m_contextRoutes = New Dictionary
    Set m_probeFilterRevisions = New Dictionary
    Set m_probeKnownReadyContexts = New Dictionary
    Set m_reportedInvalidSelectors = New Dictionary

    ResetSignalState
    ResetFileDialogCaptureState
    ResetDownloadCaptureState
    ResetNewContextCaptureState

    m_lastHudKey = ""
    m_lastHudCtx = ""
    m_lastHudRetryTick = 0
    m_contextLifecycleNeedsReconcile = True
End Sub

Private Function ReleaseTrackedSubscriptionsBeforeClearBestEffort( _
    Optional ByVal commandTimeoutMs As Long = 0) As Boolean

    ReleaseTrackedSubscriptionsBeforeClearBestEffort = True

    If m_activeSubscriptions Is Nothing Then Set m_activeSubscriptions = New Dictionary
    EnsureRetiredSubscriptionRegistry
    If m_activeSubscriptions.Count = 0 And m_retiredSubscriptionIds.Count = 0 Then Exit Function

    ' Once IDs have been issued, a disconnected socket cannot prove that the BiDi session
    ' forgot them. Report "not confirmed" so the caller can retain deferred cleanup ownership.
    If socket_ Is Nothing Then
        ReleaseTrackedSubscriptionsBeforeClearBestEffort = False
        Exit Function
    End If
    If socket_.state <> StateConnected Then
        ReleaseTrackedSubscriptionsBeforeClearBestEffort = False
        Exit Function
    End If

    On Error GoTo failed

    ' Multiple event/context registry keys may share one subscription ID because one
    ' session.subscribe call can register several events at once. Unsubscribe unique IDs only.
    Dim uniqueIds As New Dictionary
    Dim key As Variant
    Dim subId As String

    For Each key In m_activeSubscriptions.keys
        subId = CStr(m_activeSubscriptions(key))
        If Len(subId) > 0 Then
            If Not uniqueIds.Exists(subId) Then uniqueIds.Add subId, True
        End If
    Next key

    For Each key In m_retiredSubscriptionIds.keys
        subId = CStr(key)
        If Len(subId) > 0 Then
            If Not uniqueIds.Exists(subId) Then uniqueIds.Add subId, True
        End If
    Next key

    If uniqueIds.Count = 0 Then Exit Function

    Dim ids() As String
    Dim i As Long
    Dim idValue As Variant
    ReDim ids(0 To uniqueIds.Count - 1)

    i = 0
    For Each idValue In uniqueIds.keys
        ids(i) = CStr(idValue)
        i = i + 1
    Next idValue

    Dim params As New Dictionary
    params.Add "subscriptions", ids

    Dim raw As String
    raw = ExecuteBiDiCommand( _
              "session.unsubscribe", _
              params, _
              True, _
              allowAmbiguousRetry:=False, _
              allowRecoveryRetry:=False, _
              allowContextRetarget:=False, _
              commandTimeoutMs:=commandTimeoutMs)

    Call ValidateProtocolResponse(raw, "session.unsubscribe")
    Exit Function

failed:
    Dim cleanupErrNum As Long
    Dim cleanupErrDesc As String
    cleanupErrNum = Err.Number
    cleanupErrDesc = Err.description
    Err.Clear

    ' One unknown ID makes a by-ID batch invalid without removing any of the others. Fall back
    ' to one-ID requests only for that deterministic response; each single unknown ID means the
    ' desired absent state is already true. Do not expand ambiguous transport failures here.
    If cleanupErrNum = ERR_BIDI_PROTOCOL And _
       InStr(1, cleanupErrDesc, "invalid argument", vbTextCompare) > 0 Then
        Dim fallbackIds As Variant
        fallbackIds = uniqueIds.keys

        Dim fallbackTimeoutMs As Long
        fallbackTimeoutMs = commandTimeoutMs
        If fallbackTimeoutMs <= 0 Then fallbackTimeoutMs = DEFAULT_COMMAND_TIMEOUT_MS

        Dim fallbackFailure As String
        Dim j As Long
        For j = LBound(fallbackIds) To UBound(fallbackIds)
            If Not TryReleaseDeferredSubscriptionId(CStr(fallbackIds(j)), _
                                                     fallbackTimeoutMs, fallbackFailure) Then
                GoTo FallbackFailed
            End If
        Next j

        ReleaseTrackedSubscriptionsBeforeClearBestEffort = True
        Exit Function
    End If

FallbackFailed:
    ReleaseTrackedSubscriptionsBeforeClearBestEffort = False
    If m_debugMode Then
        Debug.Print "BiDi Warning: remote subscription cleanup was not confirmed. " & _
                    "Err " & CStr(cleanupErrNum) & ": " & cleanupErrDesc & _
                    IIf(Len(fallbackFailure) > 0, " | fallback=" & fallbackFailure, vbNullString)
    End If
End Function

Private Sub EnsureRetiredSubscriptionRegistry()
    If m_retiredSubscriptionIds Is Nothing Then _
        Set m_retiredSubscriptionIds = New Dictionary
End Sub

Private Sub EnsurePendingSubscriptionCleanupRegistry()
    If m_pendingSubscriptionCleanupIds Is Nothing Then _
        Set m_pendingSubscriptionCleanupIds = New Dictionary
End Sub

Private Function GetBiDiSessionIdentity(ByVal webSocketUrl As String) As String
    ' Ports and localhost address-family spelling may vary while the WebDriver session path is
    ' stable. Prefer the /session/... suffix so reconnect cleanup is tied to the actual session.
    Dim Value As String
    Value = Trim$(webSocketUrl)

    Dim p As Long
    p = InStr(1, Value, "/session/", vbTextCompare)
    If p > 0 Then Value = Mid$(Value, p)

    Dim cut As Long
    cut = InStr(1, Value, "?", vbBinaryCompare)
    If cut > 0 Then Value = Left$(Value, cut - 1)
    cut = InStr(1, Value, "#", vbBinaryCompare)
    If cut > 0 Then Value = Left$(Value, cut - 1)

    GetBiDiSessionIdentity = Value
End Function

Private Sub CaptureTrackedSubscriptionsForDeferredCleanup()
    If m_activeSubscriptions Is Nothing Then Set m_activeSubscriptions = New Dictionary
    EnsureRetiredSubscriptionRegistry
    If m_activeSubscriptions.Count = 0 And m_retiredSubscriptionIds.Count = 0 Then Exit Sub
    If Len(m_currentSessionIdentity) = 0 Then Exit Sub

    EnsurePendingSubscriptionCleanupRegistry

    If m_pendingSubscriptionCleanupIds.Count > 0 Then
        If StrComp(m_pendingSubscriptionCleanupSessionIdentity, _
                   m_currentSessionIdentity, vbBinaryCompare) <> 0 Then
            If m_debugMode Then
                Debug.Print "BiDi Warning: replacing deferred subscription cleanup ownership " & _
                            "because the tracked BiDi session identity changed."
            End If
            Set m_pendingSubscriptionCleanupIds = New Dictionary
        End If
    End If

    m_pendingSubscriptionCleanupSessionIdentity = m_currentSessionIdentity

    Dim key As Variant
    Dim subId As String
    For Each key In m_activeSubscriptions.keys
        subId = CStr(m_activeSubscriptions(key))
        If Len(subId) > 0 Then
            If Not m_pendingSubscriptionCleanupIds.Exists(subId) Then _
                m_pendingSubscriptionCleanupIds.Add subId, True
        End If
    Next key

    For Each key In m_retiredSubscriptionIds.keys
        subId = CStr(key)
        If Len(subId) > 0 Then
            If Not m_pendingSubscriptionCleanupIds.Exists(subId) Then _
                m_pendingSubscriptionCleanupIds.Add subId, True
        End If
    Next key
End Sub

Private Function TryReleaseDeferredSubscriptionId(ByVal subscriptionId As String, _
                                                   ByVal commandTimeoutMs As Long, _
                                                   ByRef failureDescription As String) As Boolean
    failureDescription = vbNullString
    On Error GoTo failed

    Dim ids(0 To 0) As String
    ids(0) = subscriptionId

    Dim params As New Dictionary
    params.Add "subscriptions", ids

    Dim raw As String
    raw = ExecuteBiDiCommand( _
              "session.unsubscribe", _
              params, _
              True, _
              allowAmbiguousRetry:=False, _
              allowRecoveryRetry:=False, _
              allowContextRetarget:=False, _
              commandTimeoutMs:=commandTimeoutMs)

    Dim json As Object
    Set json = WebJsonConverter.ParseJson(raw)
    If json Is Nothing Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:Protocol:session.unsubscribe", _
                  "session.unsubscribe returned malformed JSON during deferred cleanup."
    End If

    Dim errType As String
    If TryGetScalarTextField(json, "error", errType) Then
        ' By-ID unsubscribe reports invalid argument when this one ID is no longer known. For a
        ' single server-issued ID that is exactly the cleanup condition we need to establish.
        If StrComp(LCase$(errType), "invalid argument", vbBinaryCompare) = 0 Then
            TryReleaseDeferredSubscriptionId = True
            Exit Function
        End If
    End If

    Call ValidateProtocolResponse(raw, "session.unsubscribe")
    TryReleaseDeferredSubscriptionId = True
    Exit Function

failed:
    failureDescription = "Err " & CStr(Err.Number) & ": " & Err.description
    Err.Clear
End Function

Private Sub RecoverPendingSubscriptionCleanupOnConnect(ByVal requestedSessionIdentity As String)
    EnsurePendingSubscriptionCleanupRegistry
    If m_pendingSubscriptionCleanupIds.Count = 0 Then Exit Sub

    If StrComp(m_pendingSubscriptionCleanupSessionIdentity, _
               requestedSessionIdentity, vbBinaryCompare) <> 0 Then
        If m_debugMode Then
            Debug.Print "BiDi: Deferred subscription IDs belong to a different WebDriver session; " & _
                        "local ownership record discarded."
        End If
        Set m_pendingSubscriptionCleanupIds = New Dictionary
        m_pendingSubscriptionCleanupSessionIdentity = vbNullString
        Exit Sub
    End If

    Dim ids As Variant
    ids = m_pendingSubscriptionCleanupIds.keys

    Dim i As Long
    Dim failure As String
    For i = LBound(ids) To UBound(ids)
        If TryReleaseDeferredSubscriptionId(CStr(ids(i)), 3000, failure) Then
            If m_pendingSubscriptionCleanupIds.Exists(CStr(ids(i))) Then _
                m_pendingSubscriptionCleanupIds.Remove CStr(ids(i))
        Else
            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:ConnectTo", _
                "Same-session reconnect could not confirm cleanup of deferred subscription ID " & _
                CStr(ids(i)) & ". Start a new WebDriver session or retry ConnectTo. " & failure
        End If
    Next i

    m_pendingSubscriptionCleanupSessionIdentity = vbNullString
    If m_debugMode Then Debug.Print "BiDi: Deferred subscription cleanup completed on ConnectTo."
End Sub

Private Sub ClearStateCore(ByVal releaseRemoteSubscriptions As Boolean)
    If releaseRemoteSubscriptions Then
        If Len(m_userActionPreloadScriptId) > 0 Then
            On Error Resume Next
            StopDiscoveryUserActionPreload
            On Error GoTo 0
        End If
        Dim bodyCleanupFailure As String
        If Not ReleaseBodyDataCollectorBestEffort(bodyCleanupFailure) Then
            If m_debugMode Then Debug.Print "BiDi Warning: ClearState could not confirm body collector cleanup. " & bodyCleanupFailure
        End If
        If m_bodyCaptureRequested Then
            m_bodyCaptureActive = False
            If Len(m_bodyCaptureUnavailableReason) = 0 Then m_bodyCaptureUnavailableReason = "clear-state"
        End If
        Dim requestBodyCleanupFailure As String
        If Not ReleaseRequestBodyDataCollectorBestEffort(requestBodyCleanupFailure) Then
            If m_debugMode Then Debug.Print "BiDi Warning: ClearState could not confirm request body collector cleanup. " & requestBodyCleanupFailure
        End If
        If m_requestBodyCaptureRequested Then
            m_requestBodyCaptureActive = False
            If Len(m_requestBodyCaptureUnavailableReason) = 0 Then m_requestBodyCaptureUnavailableReason = "clear-state"
        End If
    End If

    Dim subscriptionsReleased As Boolean
    subscriptionsReleased = True

    If releaseRemoteSubscriptions Then
        subscriptionsReleased = ReleaseTrackedSubscriptionsBeforeClearBestEffort()

        If Not subscriptionsReleased Then
            ' If the socket is already gone, preserve only the issued IDs for a same-session
            ' reconnect. If it is still connected, retain the full active registry so delta
            ' subscribe logic cannot create duplicates while cleanup remains uncertain.
            If socket_ Is Nothing Then
                CaptureTrackedSubscriptionsForDeferredCleanup
                Set m_activeSubscriptions = New Dictionary
                Set m_retiredSubscriptionIds = New Dictionary
            ElseIf socket_.state <> StateConnected Then
                CaptureTrackedSubscriptionsForDeferredCleanup
                Set m_activeSubscriptions = New Dictionary
                Set m_retiredSubscriptionIds = New Dictionary
            End If
        End If
    End If

    ResetVolatileContextState

    SetMainContextUnbound
    If Not releaseRemoteSubscriptions Or subscriptionsReleased Then
        Set m_activeSubscriptions = New Dictionary
        Set m_retiredSubscriptionIds = New Dictionary
    End If
    Set m_blockingPatterns = New Collection

    If Not socket_ Is Nothing Then
        m_contextLifecycleDroppedEventsBaseline = CurrentLifecycleRelevantLossCount()
    Else
        m_contextLifecycleDroppedEventsBaseline = 0
    End If
    m_contextLifecycleNeedsReconcile = False
End Sub

Public Sub ClearState()
    RejectIfExclusiveCaptureActive "ClearState"
    ClearStateCore True
End Sub

' Session-boundary reset runs only when one session ends and another may begin.
' Flags are dropped before their collections so guarded append paths stay safe.
Private Sub ResetSessionBoundaryState()
    m_isRecording = False
    RestoreRecorderFifoCap False
    m_isProcessingQueue = False
    m_recDownloadEventsAvailable = False
    m_downloadForensicGraceArmed = False
    m_downloadForensicFailureTick = 0

    m_consecutiveCdpFailures = 0

    ' Dispatch-loss counters are session-scoped, matching the communicator loss counters.
    m_dispatchEventLossCount = 0
    m_dispatchLifecycleEventLossCount = 0
    m_dispatchDownloadEventLossCount = 0
    m_dispatchFileDialogEventLossCount = 0
    m_dispatchUnknownCriticalEventLossCount = 0

    Set m_recorderLogs = Nothing
    Set m_recSuppByKey = Nothing
    Set m_recRequestUrlById = Nothing
    Set m_recRequestKeyById = Nothing
    m_recSuppOverflowCount = 0
    m_droppedHeadCount = 0
    m_recorderStartTime = 0
    ResetRecorderRequestHopRunState
    m_recorderTopContextId = vbNullString
    m_discoveryStartInProgress = False
    m_discoveryDomCaptureEnabled = False
    m_discoveryManualPumpActive = False
    m_discoveryDomContextId = vbNullString
    m_nextDiscoveryDomPollMs = 0#
    ClearDiscoveryNavPause
    ClearDiscoveryPromptPause
    m_captureUserActions = False
    m_captureFrameDom = False
    ResetPopupActionScopeState
    m_actionSessionToken = vbNullString
    m_discoveryStopTabContextId = vbNullString
    m_discoveryStopTabToken = vbNullString
    m_discoveryStopRequested = False
    m_userActionPreloadScriptId = vbNullString
    Set m_userActionReadyRealmByContext = Nothing
    Set m_userActionSeenPushKeys = Nothing
    ResetUserActionSeqState False
    Set m_userActionCtxUrlByRealm = Nothing
    Set m_userActionLastDclRealmByContext = Nothing
    Set m_userActionContextUrlByContext = Nothing
    Set m_userActionPendingRebind = Nothing
    m_userActionRebindCount = 0
    m_userActionRebindErrors = 0
    m_userActionRebindGone = 0

    ' A session boundary makes any remote collector id meaningless. User capture patterns are
    ' wrapper preferences and intentionally survive reconnects, like the existing idle filters.
    m_bodyCaptureRequested = False
    m_bodyCaptureActive = False
    m_bodyCaptureUnavailableReason = vbNullString
    m_bodyCollectorId = vbNullString
    m_bodyCollectorContextId = vbNullString
    m_bodyCollectorCleanupRequired = False
    Set m_bodyCandidates = Nothing
    Set m_bodyCandidateCountByKey = Nothing
    Set m_bodySkipSummary = Nothing
    m_bodyCandidateSeq = 0
    Set m_bodyEvidenceById = Nothing
    Set m_bodyWaitSpans = Nothing
    m_requestBodyCaptureRequested = False
    m_requestBodyCaptureActive = False
    m_requestBodyCaptureUnavailableReason = vbNullString
    m_requestBodyCollectorId = vbNullString
    m_requestBodyCollectorContextId = vbNullString
    m_requestBodyCollectorCleanupRequired = False
    Set m_requestBodyCandidates = Nothing
    Set m_requestBodyCandidateCountByKey = Nothing
    Set m_requestBodySkipSummary = Nothing

    Set m_probeKnownReadyContexts = New Dictionary
    m_navigationDetected = False
    m_navigationContextId = ""
    ResetNavigationSupersessionWatch

    m_waitStackDepth = 0

    m_shadowUnlockerRegistered = False
    m_shadowUnlockerScriptId = vbNullString
    m_shadowUnlockerSuppressorScriptId = vbNullString
    m_shadowUnlockerContainmentRisk = False
    m_lastShadowUnlockerGuardGeneration = 0#
    Set m_autoClickerScriptIds = New Dictionary
    Set m_autoClickerTimeouts = New Dictionary
    Set m_autoClickerGenerations = New Dictionary
    Set m_autoClickerSuppressorScriptIds = New Dictionary
    Set m_autoClickerContainmentRisks = New Dictionary
    m_lastAutoClickerGuardGeneration = 0#
    ResetLastSyncState
    ResetFileDialogCaptureState
    ResetDownloadCaptureState
    ResetNewContextCaptureState
    m_downloadBehaviorCleanupRequired = False
    m_downloadBehaviorStateUnknown = False

    ClearRenderEvidenceState
    m_hasCarryoverHintForNextWait = False
    m_carryoverContextId = vbNullString
    m_carryoverNoteArmedThisWait = False
    m_carryoverNoteEmittedThisWait = False
End Sub

Private Sub SetMainContextUnbound()
    m_mainContextId = ""
    m_lostMainContextId = ""
    m_mainContextState = MainContextUnbound
End Sub

Private Sub MarkMainContextLost(ByVal contextId As String)
    If m_mainContextState <> MainContextPinned Then Exit Sub
    If StrComp(contextId, m_mainContextId, vbBinaryCompare) <> 0 Then Exit Sub

    m_lostMainContextId = m_mainContextId
    m_mainContextId = ""
    m_mainContextState = MainContextLost
End Sub

Private Sub RaiseMainContextLost()
    Dim lostId As String
    lostId = m_lostMainContextId
    If Len(lostId) = 0 Then lostId = "(unknown)"

    Err.Raise ERR_MAIN_CONTEXT_LOST, "BiDi:GetMainContextId", _
              "The pinned main browsing context was destroyed: " & lostId & _
              ". Call SetMainContextId with a surviving top-level context."
End Sub

Public Sub SetMainContextId(ByVal contextId As String)
    If Len(Trim$(contextId)) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:SetMainContextId", "contextId must not be empty."
    End If

    DrainNonBlockingRecorderQueue
    MarkLifecycleCacheStaleIfDrops

    Dim jsonRes As String
    jsonRes = ExecuteBiDiCommand("browsingContext.getTree", New Dictionary, True)

    Dim jsonTree As Object
    Set jsonTree = ValidateProtocolResponse(jsonRes, "browsingContext.getTree")

    Dim contexts As Collection
    Set contexts = GetPathObject(jsonTree, "result.contexts")
    If contexts Is Nothing Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:SetMainContextId", _
                  "No top-level browsing contexts are available."
    End If

    ReconcileContextTreeCache contexts

    If Not TopLevelContextExistsExactId(contexts, contextId) Then
        If ContextTreeContainsExactId(contexts, contextId) Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:SetMainContextId", _
                      "contextId identifies a child browsing context. The main context must be top-level."
        End If
        Err.Raise ERR_ACTION_FAILED, "BiDi:SetMainContextId", _
                  "Top-level context ID not found in browser tree: " & contextId
    End If

    m_mainContextId = contextId
    m_lostMainContextId = ""
    m_mainContextState = MainContextPinned
    m_validatedContexts(contextId) = True
End Sub

Public Function GetMainContextId() As String
    If Not m_isProcessingQueue Then DrainNonBlockingRecorderQueue
    MarkLifecycleCacheStaleIfDrops

    If m_mainContextState = MainContextLost Then RaiseMainContextLost

    If m_mainContextState = MainContextPinned And _
       Len(m_mainContextId) > 0 And _
       Not m_contextLifecycleNeedsReconcile Then
        GetMainContextId = m_mainContextId
        Exit Function
    End If

    GetMainContextId = UpdateMainContextId(True, True)
End Function

Public Function UpdateMainContextId(Optional ByVal forceRefresh As Boolean = False, _
                                    Optional ByVal Silent As Boolean = False) As String
    If Not m_isProcessingQueue Then DrainNonBlockingRecorderQueue
    MarkLifecycleCacheStaleIfDrops

    If m_mainContextState = MainContextLost Then RaiseMainContextLost

    If m_mainContextState = MainContextPinned And _
       Len(m_mainContextId) > 0 And _
       Not forceRefresh And _
       Not m_contextLifecycleNeedsReconcile Then
        UpdateMainContextId = m_mainContextId
        Exit Function
    End If

    Dim jsonRes As String
    jsonRes = ExecuteBiDiCommand("browsingContext.getTree", New Dictionary, Silent)

    Dim jsonTree As Object
    Set jsonTree = ValidateProtocolResponse(jsonRes, "browsingContext.getTree")

    Dim contexts As Collection
    Set contexts = GetPathObject(jsonTree, "result.contexts")
    If contexts Is Nothing Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:UpdateMainContextId", _
                  "Failed to read the top-level browsing context list."
    End If

    Dim pinnedId As String
    pinnedId = m_mainContextId
    ReconcileContextTreeCache contexts

    If m_mainContextState = MainContextPinned Then
        If TopLevelContextExistsExactId(contexts, pinnedId) Then
            m_mainContextId = pinnedId
            m_validatedContexts(pinnedId) = True
            UpdateMainContextId = pinnedId
            Exit Function
        End If

        MarkMainContextLost pinnedId
        RaiseMainContextLost
    End If

    If m_mainContextState = MainContextLost Then RaiseMainContextLost

    If contexts.Count = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:UpdateMainContextId", _
                  "No top-level browsing context is available."
    End If

    If contexts.Count <> 1 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:UpdateMainContextId", _
                  "Multiple top-level browsing contexts exist. Call SetMainContextId explicitly."
    End If

    Dim onlyContext As Dictionary
    On Error Resume Next
    Set onlyContext = contexts(1)
    Dim onlyContextErr As Long: onlyContextErr = Err.Number
    On Error GoTo 0
    If onlyContextErr <> 0 Or onlyContext Is Nothing Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:UpdateMainContextId", _
                  "The only top-level browsing context has an invalid structure."
    End If

    Dim contextId As String
    contextId = RequirePathString( _
        onlyContext, "context", ERR_ACTION_FAILED, _
        "BiDi:UpdateMainContextId", _
        "The only top-level browsing context has no context ID.")

    m_mainContextId = contextId
    m_lostMainContextId = ""
    m_mainContextState = MainContextPinned
    m_validatedContexts(contextId) = True
    UpdateMainContextId = contextId
End Function

Private Function ResolveTargetContext(ByVal contextId As String) As String
    If Not m_isProcessingQueue Then DrainNonBlockingRecorderQueue
    MarkLifecycleCacheStaleIfDrops

    If contextId = "" Then
        ResolveTargetContext = GetMainContextId()
        Exit Function
    End If

    If m_mainContextState = MainContextPinned Then
        If StrComp(contextId, m_mainContextId, vbBinaryCompare) = 0 And _
           Not m_contextLifecycleNeedsReconcile Then
            ResolveTargetContext = contextId
            Exit Function
        End If
    End If

    If m_validatedContexts Is Nothing Then Set m_validatedContexts = New Dictionary
    If Not m_contextLifecycleNeedsReconcile Then
        If m_validatedContexts.Exists(contextId) Then
            ResolveTargetContext = contextId
            Exit Function
        End If
    End If

    Dim treeJson As String
    treeJson = ExecuteBiDiCommand("browsingContext.getTree", New Dictionary, True)

    Dim jsonTree As Object
    Set jsonTree = ValidateProtocolResponse(treeJson, "browsingContext.getTree")

    Dim contexts As Collection
    Set contexts = GetPathObject(jsonTree, "result.contexts")

    If Not contexts Is Nothing Then
        ReconcileContextTreeCache contexts
        If ContextTreeContainsExactId(contexts, contextId) Then
            m_validatedContexts(contextId) = True
            ResolveTargetContext = contextId
            Exit Function
        End If
    End If

    Err.Raise ERR_ACTION_FAILED, "BiDi:ResolveTargetContext", _
              "Context ID not found in browser tree: " & contextId & _
              ". The tab/window may have been closed or the ID is invalid."
End Function

Private Function SaturatedLossSum(ByVal specificLoss As Long, _
                                  ByVal unknownLoss As Long) As Long
    Dim total As Double
    total = CDbl(specificLoss) + CDbl(unknownLoss)

    If total >= 2147483647# Then
        SaturatedLossSum = 2147483647
    Else
        SaturatedLossSum = CLng(total)
    End If
End Function

Private Function CurrentTotalAsyncEventLossCount() As Long
    If socket_ Is Nothing Then
        CurrentTotalAsyncEventLossCount = m_dispatchEventLossCount
        Exit Function
    End If

    CurrentTotalAsyncEventLossCount = SaturatedLossSum( _
        socket_.TotalAsyncEventLossCount, _
        m_dispatchEventLossCount)
End Function

Private Function CurrentLifecycleRelevantLossCount() As Long
    Dim dispatchLoss As Long
    dispatchLoss = SaturatedLossSum( _
        m_dispatchLifecycleEventLossCount, _
        m_dispatchUnknownCriticalEventLossCount)

    If socket_ Is Nothing Then
        CurrentLifecycleRelevantLossCount = dispatchLoss
        Exit Function
    End If

    CurrentLifecycleRelevantLossCount = SaturatedLossSum( _
        SaturatedLossSum(socket_.LifecycleEventLossCount, socket_.UnknownCriticalEventLossCount), _
        dispatchLoss)
End Function

Private Function CurrentDownloadRelevantLossCount() As Long
    Dim dispatchLoss As Long
    dispatchLoss = SaturatedLossSum( _
        m_dispatchDownloadEventLossCount, _
        m_dispatchUnknownCriticalEventLossCount)

    If socket_ Is Nothing Then
        CurrentDownloadRelevantLossCount = dispatchLoss
        Exit Function
    End If

    CurrentDownloadRelevantLossCount = SaturatedLossSum( _
        SaturatedLossSum(socket_.DownloadEventLossCount, socket_.UnknownCriticalEventLossCount), _
        dispatchLoss)
End Function

Private Function CurrentFileDialogRelevantLossCount() As Long
    Dim dispatchLoss As Long
    dispatchLoss = SaturatedLossSum( _
        m_dispatchFileDialogEventLossCount, _
        m_dispatchUnknownCriticalEventLossCount)

    If socket_ Is Nothing Then
        CurrentFileDialogRelevantLossCount = dispatchLoss
        Exit Function
    End If

    CurrentFileDialogRelevantLossCount = SaturatedLossSum( _
        SaturatedLossSum(socket_.FileDialogEventLossCount, socket_.UnknownCriticalEventLossCount), _
        dispatchLoss)
End Function

Private Sub MarkLifecycleCacheStaleIfDrops()
    If socket_ Is Nothing Then Exit Sub

    Dim currentDrops As Long
    currentDrops = CurrentLifecycleRelevantLossCount()

    If currentDrops <> m_contextLifecycleDroppedEventsBaseline Then
        Set m_validatedContexts = New Dictionary
        m_contextLifecycleNeedsReconcile = True
        m_contextLifecycleDroppedEventsBaseline = currentDrops
    End If
End Sub

Private Sub ReconcileContextTreeCache(ByVal contexts As Collection)
    Set m_validatedContexts = New Dictionary
    CacheContextTreeIds contexts

    If m_mainContextState = MainContextPinned Then
        If Not TopLevelContextExistsExactId(contexts, m_mainContextId) Then
            MarkMainContextLost m_mainContextId
        End If
    End If

    If Not socket_ Is Nothing Then
        m_contextLifecycleDroppedEventsBaseline = CurrentLifecycleRelevantLossCount()
    End If
    m_contextLifecycleNeedsReconcile = False
End Sub

Private Sub CacheContextTreeIds(ByVal contextList As Collection, _
                                Optional ByVal currentDepth As Long = 0)
    Const MAX_RECURSION_DEPTH As Long = 20
    On Error GoTo CacheError
    If currentDepth > MAX_RECURSION_DEPTH Then Exit Sub

    Dim ctx As Dictionary
    For Each ctx In contextList
        Dim contextId As String
        contextId = GetPathString(ctx, "context")
        If Len(contextId) > 0 Then m_validatedContexts(contextId) = True

        Dim childContexts As Object
        If TryGetObjectField(ctx, "children", childContexts) Then
            CacheContextTreeIds childContexts, currentDepth + 1
        End If
    Next ctx
    Exit Sub

CacheError:
    If Err.Number = 28 Then
        Debug.Print "BiDi Critical: Stack overflow detected in CacheContextTreeIds"
    ElseIf m_debugMode Then
        Debug.Print "BiDi Error in CacheContextTreeIds: " & Err.description
    End If
End Sub

Private Function TopLevelContextExistsExactId(ByVal contextList As Collection, _
                                              ByVal targetContextId As String) As Boolean
    On Error GoTo SearchError

    Dim ctx As Dictionary
    For Each ctx In contextList
        If StrComp(GetPathString(ctx, "context"), targetContextId, vbBinaryCompare) = 0 Then
            TopLevelContextExistsExactId = True
            Exit Function
        End If
    Next ctx
    Exit Function

SearchError:
    If m_debugMode Then Debug.Print "BiDi Error in TopLevelContextExistsExactId: " & Err.description
End Function

Private Function FindContextInfoExactId(ByVal contextList As Collection, _
                                        ByVal targetContextId As String, _
                                        Optional ByVal currentDepth As Long = 0) As Dictionary
    Const MAX_RECURSION_DEPTH As Long = 20
    On Error GoTo SearchError
    If currentDepth > MAX_RECURSION_DEPTH Then Exit Function

    Dim ctx As Dictionary
    For Each ctx In contextList
        If StrComp(GetPathString(ctx, "context"), targetContextId, vbBinaryCompare) = 0 Then
            Set FindContextInfoExactId = ctx
            Exit Function
        End If

        Dim childContexts As Object
        If TryGetObjectField(ctx, "children", childContexts) Then
            Dim childMatch As Dictionary
            Set childMatch = FindContextInfoExactId(childContexts, targetContextId, currentDepth + 1)
            If Not childMatch Is Nothing Then
                Set FindContextInfoExactId = childMatch
                Exit Function
            End If
        End If
    Next ctx
    Exit Function

SearchError:
    If Err.Number = 28 Then
        Debug.Print "BiDi Critical: Stack overflow detected in FindContextInfoExactId"
    ElseIf m_debugMode Then
        Debug.Print "BiDi Error in FindContextInfoExactId: " & Err.description
    End If
End Function

Private Function ContextTreeContainsExactId(ByVal contextList As Collection, _
                                            ByVal targetContextId As String, _
                                            Optional ByVal currentDepth As Long = 0) As Boolean
    Const MAX_RECURSION_DEPTH As Long = 20

    On Error GoTo SearchError

    If currentDepth > MAX_RECURSION_DEPTH Then
        If m_debugMode Then
            Debug.Print "BiDi Warning: Max context-tree recursion depth reached (" & _
                        MAX_RECURSION_DEPTH & ")"
        End If
        Exit Function
    End If

    Dim ctx As Dictionary
    For Each ctx In contextList
        If ctx.Exists("context") Then
            If StrComp(CStr(ctx("context")), targetContextId, vbBinaryCompare) = 0 Then
                ContextTreeContainsExactId = True
                Exit Function
            End If
        End If

        Dim childContexts As Object
        If TryGetObjectField(ctx, "children", childContexts) Then
            If ContextTreeContainsExactId(childContexts, targetContextId, _
                                         currentDepth + 1) Then
                ContextTreeContainsExactId = True
                Exit Function
            End If
        End If
    Next ctx

    Exit Function

SearchError:
    If Err.Number = 28 Then ' Out of stack space
        Debug.Print "BiDi Critical: Stack overflow detected in ContextTreeContainsExactId"
    ElseIf m_debugMode Then
        Debug.Print "BiDi Error in ContextTreeContainsExactId: " & Err.description
    End If
End Function

Private Function GetScriptRealmId(Optional ByVal contextId As String = "", _
                                 Optional ByVal forceRefresh As Boolean = False, _
                                 Optional ByVal Silent As Boolean = False) As String
    Dim targetCtx As String
    If contextId <> "" Then targetCtx = contextId Else targetCtx = GetMainContextId()
    If targetCtx = "" Then Exit Function

    If m_cachedRealmIds Is Nothing Then Set m_cachedRealmIds = New Dictionary

    If Not forceRefresh Then
        If m_cachedRealmIds.Exists(targetCtx) Then
            GetScriptRealmId = m_cachedRealmIds(targetCtx)
            Exit Function
        End If
    End If

    Dim params As New Dictionary
    params.Add "context", targetCtx
    
    Dim jsonRes As String
    On Error Resume Next
    jsonRes = ExecuteBiDiCommand("script.getRealms", params, Silent, _
                                allowContextRetarget:=(targetCtx = m_mainContextId))
    Dim realmErr As Long: realmErr = Err.Number
    Dim realmErrDesc As String: realmErrDesc = Err.description
    On Error GoTo 0
    
    If realmErr <> 0 Then
        If m_debugMode Then
            Debug.Print "BiDi: getRealms failed for context " & Left$(targetCtx, 16) & _
                        "... (Err " & realmErr & ": " & realmErrDesc & ")"
        End If
        GetScriptRealmId = ""
        Exit Function
    End If
    
    Dim realms As Collection
    Set realms = GetPathObject(WebJsonConverter.ParseJson(jsonRes), "result.realms")
    
    Dim foundRealmId As String: foundRealmId = ""
    
    If Not realms Is Nothing Then
        If realms.Count > 0 Then
            Dim r As Dictionary
            For Each r In realms
                If r.Exists("type") Then
                    If r("type") = "window" Then
                        foundRealmId = CStr(r("realm"))
                        Exit For
                    End If
                End If
            Next r
            If foundRealmId = "" Then foundRealmId = CStr(realms(1)("realm"))
        End If
    End If
    
    If foundRealmId <> "" Then
        m_cachedRealmIds(targetCtx) = foundRealmId
    End If
    
    GetScriptRealmId = foundRealmId
End Function

Private Function GetCdpSessionId(Optional ByVal forceUpdate As Boolean = False) As String
    If m_mainContextId = "" Then UpdateMainContextId True, True
    
    If Not forceUpdate And m_cdpSessionId <> "" Then
        GetCdpSessionId = m_cdpSessionId: Exit Function
    End If

    Dim params As New Dictionary: params.Add "context", m_mainContextId
    
    Dim strRes As String: strRes = ExecuteBiDiCommand("goog:cdp.getSession", params, True)
    Dim json As Object: Set json = WebJsonConverter.ParseJson(strRes)
    Dim sessionId As String: sessionId = GetPathString(json, "result.session")
    
    ' GetCdpSessionId is a value/cache getter for the main ExecuteCDPCommand path.
    ' Failure increment and successful-command reset for that path are owned by
    ' ExecuteCDPCommand. Other explicit session-state paths may reset the shared counter.
    If sessionId <> "" Then
        m_cdpSessionId = sessionId
        GetCdpSessionId = m_cdpSessionId
    Else
        GetCdpSessionId = ""
    End If
End Function

Public Sub DetachCurrentCdpSession()
    If m_cdpSessionId = "" Then Exit Sub
    
    On Error Resume Next
    Dim params As New Dictionary
    params.Add "session", m_cdpSessionId
    ExecuteBiDiCommand "goog:cdp.detachSession", params
    On Error GoTo 0
    
    m_cdpSessionId = ""
    m_consecutiveCdpFailures = 0
End Sub

' AutoClicker uses script.addPreloadScript. addPreloadScript is state-changing and a lost
' response can mean that the browser installed a preload whose script ID the wrapper never learned.
' A7 makes browser-side behavior generation-idempotent.
Public Sub ExecuteRegisterAutoClicker(ByVal xpath As Variant, _
                                      Optional ByVal timeoutMs As Long = 30000, _
                                      Optional ByVal searchShadow As Boolean = False, _
                                      Optional ByVal requireUnlocker As Boolean = False)
    Const METHOD_NAME As String = "ExecuteRegisterAutoClicker"
    Call SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, xpath)
    ExecuteRegisterAutoClickerCore BuildAutoClickerKey(xpath, searchShadow, METHOD_NAME), _
                                   timeoutMs, METHOD_NAME
End Sub

Private Sub ExecuteRegisterAutoClickerCore(ByVal registrationKey As String, _
                                           ByVal timeoutMs As Long, _
                                           ByVal callerName As String)
    Dim vTimeoutMs As Long
    vTimeoutMs = SanitizeMs(timeoutMs, "timeoutMs", 30000)

    EnsureAutoClickerRegistry

    If m_autoClickerScriptIds.Exists(registrationKey) Then
        Dim existingTimeout As Long
        existingTimeout = CLng(m_autoClickerTimeouts(registrationKey))

        If existingTimeout = vTimeoutMs Then
            If m_debugMode Then
                Debug.Print "BiDi: AutoClicker already registered for " & _
                            AutoClickerLocatorSummary(registrationKey) & _
                            " (ID: " & CStr(m_autoClickerScriptIds(registrationKey)) & ")"
            End If
            Exit Sub
        End If

        Dim oldScriptId As String
        oldScriptId = CStr(m_autoClickerScriptIds(registrationKey))

        Dim removeErrNum As Long
        Dim removeErrSource As String
        Dim removeErrDesc As String
        If Not TryRemovePreloadScript(oldScriptId, True, removeErrNum, removeErrSource, removeErrDesc) Then
            Dim removeRaiseNum As Long
            removeRaiseNum = removeErrNum
            If removeRaiseNum = 0 Then removeRaiseNum = ERR_BIDI_PROTOCOL

            Err.Raise removeRaiseNum, "BiDi:" & callerName, _
                      "AutoClicker replacement aborted because the previous tracked preload script " & _
                      "could not be confirmed removed. " & AutoClickerLocatorSummary(registrationKey) & _
                      AppendErrorDescription(removeErrDesc)
        End If

        RemoveTrackedAutoClickerRegistration registrationKey

        Dim replacementSuppressorId As String
        Dim suppressErrNum As Long
        Dim suppressErrSource As String
        Dim suppressErrDesc As String
        If Not TryInstallAutoClickerSuppressor(registrationKey, replacementSuppressorId, _
                                               suppressErrNum, suppressErrSource, suppressErrDesc) Then
            Dim suppressRaiseNum As Long
            suppressRaiseNum = suppressErrNum
            If suppressRaiseNum = 0 Then suppressRaiseNum = ERR_BIDI_PROTOCOL

            Err.Raise suppressRaiseNum, "BiDi:" & callerName, _
                      "AutoClicker replacement stopped after removing the previous tracked preload " & _
                      "because residual-orphan containment could not be confirmed. " & _
                      AutoClickerLocatorSummary(registrationKey) & _
                      AppendErrorDescription(suppressErrDesc)
        End If
    ElseIf m_autoClickerContainmentRisks.Exists(registrationKey) Then
        Dim riskSuppressorId As String
        Dim riskErrNum As Long
        Dim riskErrSource As String
        Dim riskErrDesc As String
        If Not TryInstallAutoClickerSuppressor(registrationKey, riskSuppressorId, _
                                               riskErrNum, riskErrSource, riskErrDesc) Then
            Dim riskRaiseNum As Long
            riskRaiseNum = riskErrNum
            If riskRaiseNum = 0 Then riskRaiseNum = ERR_BIDI_PROTOCOL

            Err.Raise riskRaiseNum, "BiDi:" & callerName, _
                      "AutoClicker registration blocked because a prior ambiguous preload could not " & _
                      "be contained. " & AutoClickerLocatorSummary(registrationKey) & _
                      AppendErrorDescription(riskErrDesc)
        End If
    End If

    Me.ExecuteSessionSubscribe "log.entryAdded", , True

    Dim generation As Double
    generation = NextAutoClickerGuardGeneration()

    Dim scriptId As String
    Dim addErrNum As Long
    Dim addErrSource As String
    Dim addErrDesc As String

    If Not TryAddAutoClickerPreload(registrationKey, vTimeoutMs, generation, True, scriptId, _
                                    addErrNum, addErrSource, addErrDesc) Then
        Dim finalDesc As String
        finalDesc = addErrDesc

        If IsAmbiguousDispatchFailure(addErrNum, addErrSource, addErrDesc) Then
            LogSignalLine "[AUTOCLICKER-AMBIGUOUS] " & AutoClickerSignalLocator(registrationKey) & _
                          " | generation=" & AutoClickerGenerationLiteral(generation) & _
                          " | error=" & CStr(addErrNum)

            Dim containmentId As String
            Dim containmentErrNum As Long
            Dim containmentErrSource As String
            Dim containmentErrDesc As String

            If TryInstallAutoClickerSuppressor(registrationKey, containmentId, _
                                               containmentErrNum, containmentErrSource, containmentErrDesc) Then
                finalDesc = finalDesc & vbCrLf & _
                            "AutoClickerAmbiguousContained: a higher-generation inert preload was " & _
                            "installed, so any untracked registration from the ambiguous dispatch " & _
                            "cannot click in future realms."
            Else
                MarkAutoClickerContainmentRisk registrationKey
                finalDesc = finalDesc & vbCrLf & _
                            "AutoClickerAmbiguousUncontained: browser-side registration state may " & _
                            "remain active because the containment preload could not be confirmed." & _
                            AppendErrorDescription(containmentErrDesc)
            End If
        End If

        Dim addRaiseNum As Long
        addRaiseNum = addErrNum
        If addRaiseNum = 0 Then addRaiseNum = ERR_BIDI_PROTOCOL

        Dim addRaiseSource As String
        addRaiseSource = addErrSource
        If Len(addRaiseSource) = 0 Then addRaiseSource = "BiDi:" & callerName

        Err.Raise addRaiseNum, addRaiseSource, finalDesc
    End If

    m_autoClickerScriptIds.Add registrationKey, scriptId
    m_autoClickerTimeouts.Add registrationKey, vTimeoutMs
    m_autoClickerGenerations.Add registrationKey, generation
    If m_autoClickerContainmentRisks.Exists(registrationKey) Then _
        m_autoClickerContainmentRisks.Remove registrationKey

    BestEffortRemoveKnownAutoClickerSuppressor registrationKey

    If m_debugMode Then
        Debug.Print "BiDi: AutoClicker registered for " & AutoClickerLocatorSummary(registrationKey) & _
                    " (ID: " & scriptId & ", timeoutMs=" & CStr(vTimeoutMs) & _
                    ", generation=" & AutoClickerGenerationLiteral(generation) & ")"
    End If
End Sub

Public Function ExecuteUnregisterAutoClicker(ByVal xpath As Variant, _
                                             Optional ByVal searchShadow As Boolean = False) As Boolean
    Const METHOD_NAME As String = "ExecuteUnregisterAutoClicker"
    ExecuteUnregisterAutoClicker = ExecuteUnregisterAutoClickerCore( _
        BuildAutoClickerKey(xpath, searchShadow, METHOD_NAME), METHOD_NAME)
End Function

Private Function ExecuteUnregisterAutoClickerCore(ByVal registrationKey As String, _
                                                  ByVal callerName As String) As Boolean
    EnsureAutoClickerRegistry

    Dim hadTrackedRegistration As Boolean
    Dim hadContainmentRisk As Boolean
    hadTrackedRegistration = m_autoClickerScriptIds.Exists(registrationKey)
    hadContainmentRisk = m_autoClickerContainmentRisks.Exists(registrationKey)

    If Not hadTrackedRegistration And Not hadContainmentRisk Then Exit Function

    If hadTrackedRegistration Then
        Dim scriptId As String
        scriptId = CStr(m_autoClickerScriptIds(registrationKey))

        Dim errNum As Long
        Dim errSource As String
        Dim errDesc As String
        If Not TryRemovePreloadScript(scriptId, True, errNum, errSource, errDesc) Then
            Dim removeRaiseNum As Long
            removeRaiseNum = errNum
            If removeRaiseNum = 0 Then removeRaiseNum = ERR_BIDI_PROTOCOL

            Err.Raise removeRaiseNum, "BiDi:" & callerName, _
                      "AutoClicker tracked preload removal could not be confirmed. " & _
                      AutoClickerLocatorSummary(registrationKey) & AppendErrorDescription(errDesc)
        End If

        RemoveTrackedAutoClickerRegistration registrationKey
    End If

    Dim suppressorId As String
    Dim suppressErrNum As Long
    Dim suppressErrSource As String
    Dim suppressErrDesc As String
    If Not TryInstallAutoClickerSuppressor(registrationKey, suppressorId, _
                                           suppressErrNum, suppressErrSource, suppressErrDesc) Then
        MarkAutoClickerContainmentRisk registrationKey

        Dim suppressRaiseNum As Long
        suppressRaiseNum = suppressErrNum
        If suppressRaiseNum = 0 Then suppressRaiseNum = ERR_BIDI_PROTOCOL

        Err.Raise suppressRaiseNum, "BiDi:" & callerName, _
                  "AutoClicker tracked preload was removed, but residual-orphan containment could " & _
                  "not be confirmed. " & AutoClickerLocatorSummary(registrationKey) & _
                  AppendErrorDescription(suppressErrDesc)
    End If

    ExecuteUnregisterAutoClickerCore = True

    If m_debugMode Then
        Debug.Print "BiDi: AutoClicker unregistered/contained for " & _
                    AutoClickerLocatorSummary(registrationKey) & _
                    " (suppressor ID: " & suppressorId & ")"
    End If
End Function

Private Function AppendErrorDescription(ByVal description As String) As String
    If Len(description) > 0 Then AppendErrorDescription = vbCrLf & description
End Function

Private Function BuildAutoClickerXPathKey(ByVal xpath As String) As String
    BuildAutoClickerXPathKey = "X|" & xpath
End Function

' "X|<xpath>" for document XPath; "S|<json array>" for Shadow scope chains.
Private Function BuildAutoClickerKey(ByVal xpath As Variant, _
                                     ByVal searchShadow As Boolean, _
                                     ByVal callerName As String) As String
    If searchShadow Then
        BuildAutoClickerKey = "S|" & BuildShadowXPathJson(xpath, callerName)
        Exit Function
    End If
    If IsArray(xpath) Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "An XPath scope chain (Array) requires searchShadow:=True."
    End If
    BuildAutoClickerKey = BuildAutoClickerXPathKey(CStr(xpath))
End Function

' Validated Shadow XPath scope chain as a JSON array literal for browser-side scripts.
Private Function BuildShadowXPathJson(ByVal xpaths As Variant, _
                                      ByVal callerName As String) As String
    Dim body As String
    Dim itemCount As Long
    Dim i As Long

    If IsArray(xpaths) Then
        For i = LBound(xpaths) To UBound(xpaths)
            If itemCount > 0 Then body = body & ","
            body = body & WebJsonConverter.ConvertToJson( _
                NormalizeShadowXPath(CStr(xpaths(i)), callerName))
            itemCount = itemCount + 1
        Next i
    ElseIf VarType(xpaths) = vbString Then
        body = WebJsonConverter.ConvertToJson(NormalizeShadowXPath(CStr(xpaths), callerName))
        itemCount = 1
    Else
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow XPath locator must be a String or an array of Strings."
    End If

    If itemCount = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Shadow XPath path must contain at least one XPath."
    End If

    BuildShadowXPathJson = "[" & body & "]"
End Function

Private Function AutoClickerLocatorSummary(ByVal registrationKey As String) As String
    If Left$(registrationKey, 2) = "X|" Then
        AutoClickerLocatorSummary = "XPath=" & Mid$(registrationKey, 3)
    ElseIf Left$(registrationKey, 2) = "S|" Then
        AutoClickerLocatorSummary = "ShadowXPath=" & Mid$(registrationKey, 3)
    Else
        AutoClickerLocatorSummary = "LocatorKey=" & registrationKey
    End If
End Function

Private Function AutoClickerSignalLocator(ByVal registrationKey As String) As String
    If Left$(registrationKey, 2) = "X|" Then
        AutoClickerSignalLocator = "xpath=" & Mid$(registrationKey, 3)
    ElseIf Left$(registrationKey, 2) = "S|" Then
        AutoClickerSignalLocator = "shadowXPath=" & Mid$(registrationKey, 3)
    Else
        AutoClickerSignalLocator = "locatorKey=" & registrationKey
    End If
End Function

Private Sub EnsureAutoClickerRegistry()
    If m_autoClickerScriptIds Is Nothing Then Set m_autoClickerScriptIds = New Dictionary
    If m_autoClickerTimeouts Is Nothing Then Set m_autoClickerTimeouts = New Dictionary
    If m_autoClickerGenerations Is Nothing Then Set m_autoClickerGenerations = New Dictionary
    If m_autoClickerSuppressorScriptIds Is Nothing Then Set m_autoClickerSuppressorScriptIds = New Dictionary
    If m_autoClickerContainmentRisks Is Nothing Then Set m_autoClickerContainmentRisks = New Dictionary
End Sub

Private Sub RemoveTrackedAutoClickerRegistration(ByVal registrationKey As String)
    If m_autoClickerScriptIds.Exists(registrationKey) Then m_autoClickerScriptIds.Remove registrationKey
    If m_autoClickerTimeouts.Exists(registrationKey) Then m_autoClickerTimeouts.Remove registrationKey
    If m_autoClickerGenerations.Exists(registrationKey) Then m_autoClickerGenerations.Remove registrationKey
End Sub

Private Sub MarkAutoClickerContainmentRisk(ByVal registrationKey As String)
    If Not m_autoClickerContainmentRisks.Exists(registrationKey) Then
        m_autoClickerContainmentRisks.Add registrationKey, True
    End If
End Sub

' QueryPerformanceCounter is system-wide and monotonic across wrapper instances. Convert its
' millisecond value to an integer-like microsecond generation; the local floor guarantees strict
' increase even when two registrations happen inside one timer quantum.
Private Function NextAutoClickerGuardGeneration() As Double
    Dim candidate As Double
    candidate = Fix(socket_.nowMs() * 1000#)

    If candidate <= m_lastAutoClickerGuardGeneration Then
        candidate = m_lastAutoClickerGuardGeneration + 1#
    End If

    m_lastAutoClickerGuardGeneration = candidate
    NextAutoClickerGuardGeneration = candidate
End Function

Private Function AutoClickerGenerationLiteral(ByVal generation As Double) As String
    AutoClickerGenerationLiteral = Format$(generation, "0")
End Function

Private Function BuildAutoClickerPreloadSource(ByVal registrationKey As String, _
                                               ByVal timeoutMs As Long, _
                                               ByVal generation As Double, _
                                               ByVal enabled As Boolean) As String
    Dim locatorMode As String
    Dim locatorJson As String
    Dim guardKeyJson As String

    If Left$(registrationKey, 2) = "X|" Then
        locatorMode = "xpath"
        locatorJson = WebJsonConverter.ConvertToJson(Mid$(registrationKey, 3))
        ' Keep the historical raw-XPath browser guard key so older XPath preloads remain containable.
        guardKeyJson = locatorJson
    ElseIf Left$(registrationKey, 2) = "S|" Then
        locatorMode = "shadow"
        locatorJson = Mid$(registrationKey, 3)
        guardKeyJson = WebJsonConverter.ConvertToJson("shadow|" & locatorJson)
    Else
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:BuildAutoClickerPreloadSource", _
                  "Invalid AutoClicker registration key."
    End If

    Dim enabledLiteral As String
    If enabled Then
        enabledLiteral = "true"
    Else
        enabledLiteral = "false"
    End If

    Dim sourceJs As String
    sourceJs = GetActionJs("autoclicker")
    sourceJs = Replace(sourceJs, "{{KEY}}", guardKeyJson)
    sourceJs = Replace(sourceJs, "{{MODE}}", WebJsonConverter.ConvertToJson(locatorMode))
    sourceJs = Replace(sourceJs, "{{LOCATOR}}", locatorJson)
    sourceJs = Replace(sourceJs, "{{TIMEOUT}}", CStr(timeoutMs))
    sourceJs = Replace(sourceJs, "{{GENERATION}}", AutoClickerGenerationLiteral(generation))
    sourceJs = Replace(sourceJs, "{{ENABLED}}", enabledLiteral)
    BuildAutoClickerPreloadSource = sourceJs
End Function

Private Function TryAddAutoClickerPreload(ByVal registrationKey As String, _
                                          ByVal timeoutMs As Long, _
                                          ByVal generation As Double, _
                                          ByVal enabled As Boolean, _
                                          ByRef scriptId As String, _
                                          ByRef failureNumber As Long, _
                                          ByRef failureSource As String, _
                                          ByRef failureDescription As String) As Boolean
    scriptId = vbNullString
    failureNumber = 0
    failureSource = vbNullString
    failureDescription = vbNullString

    On Error GoTo failed

    Dim params As New Dictionary
    params.Add "functionDeclaration", _
               BuildAutoClickerPreloadSource(registrationKey, timeoutMs, generation, enabled)

    Dim strRes As String
    strRes = ExecuteBiDiCommand("script.addPreloadScript", params, True, _
                                allowAmbiguousRetry:=False)

    Dim json As Object
    Set json = ValidateProtocolResponse(strRes, "script.addPreloadScript")

    scriptId = RequirePathString( _
        json, "result.script", ERR_BIDI_PROTOCOL, _
        "BiDi:Protocol:script.addPreloadScript", _
        "AutoClicker preload registration succeeded without returning result.script.")

    TryAddAutoClickerPreload = True
    Exit Function

failed:
    failureNumber = Err.Number
    failureSource = Err.source
    failureDescription = Err.description
    Err.Clear
End Function

Private Function TryInstallAutoClickerSuppressor(ByVal registrationKey As String, _
                                                 ByRef scriptId As String, _
                                                 ByRef failureNumber As Long, _
                                                 ByRef failureSource As String, _
                                                 ByRef failureDescription As String) As Boolean
    EnsureAutoClickerRegistry

    Dim previousSuppressorId As String
    If m_autoClickerSuppressorScriptIds.Exists(registrationKey) Then
        previousSuppressorId = CStr(m_autoClickerSuppressorScriptIds(registrationKey))
    End If

    Dim generation As Double
    generation = NextAutoClickerGuardGeneration()

    If Not TryAddAutoClickerPreload(registrationKey, 0, generation, False, scriptId, _
                                    failureNumber, failureSource, failureDescription) Then
        MarkAutoClickerContainmentRisk registrationKey
        LogSignalLine "[AUTOCLICKER-CONTAINMENT-FAILED] " & _
                      AutoClickerSignalLocator(registrationKey) & _
                      " | generation=" & AutoClickerGenerationLiteral(generation) & _
                      " | error=" & CStr(failureNumber)
        Exit Function
    End If

    If m_autoClickerSuppressorScriptIds.Exists(registrationKey) Then
        m_autoClickerSuppressorScriptIds(registrationKey) = scriptId
    Else
        m_autoClickerSuppressorScriptIds.Add registrationKey, scriptId
    End If

    If m_autoClickerContainmentRisks.Exists(registrationKey) Then _
        m_autoClickerContainmentRisks.Remove registrationKey

    If Len(previousSuppressorId) > 0 And _
       StrComp(previousSuppressorId, scriptId, vbBinaryCompare) <> 0 Then
        Dim oldErrNum As Long
        Dim oldErrSource As String
        Dim oldErrDesc As String
        Call TryRemovePreloadScript(previousSuppressorId, False, oldErrNum, oldErrSource, oldErrDesc)
    End If

    LogSignalLine "[AUTOCLICKER-CONTAINED] " & AutoClickerSignalLocator(registrationKey) & _
                  " | generation=" & AutoClickerGenerationLiteral(generation) & _
                  " | suppressorId=" & scriptId

    TryInstallAutoClickerSuppressor = True
End Function

Private Sub BestEffortRemoveKnownAutoClickerSuppressor(ByVal registrationKey As String)
    EnsureAutoClickerRegistry
    If Not m_autoClickerSuppressorScriptIds.Exists(registrationKey) Then Exit Sub

    Dim scriptId As String
    scriptId = CStr(m_autoClickerSuppressorScriptIds(registrationKey))

    Dim errNum As Long
    Dim errSource As String
    Dim errDesc As String
    If TryRemovePreloadScript(scriptId, False, errNum, errSource, errDesc) Then
        m_autoClickerSuppressorScriptIds.Remove registrationKey
    Else
        LogSignalLine "[AUTOCLICKER-SUPPRESSOR-RESIDUAL] " & _
                      AutoClickerSignalLocator(registrationKey) & _
                      " | suppressorId=" & scriptId & _
                      " | error=" & CStr(errNum)
    End If
End Sub

Private Function TryRemovePreloadScript(ByVal scriptId As String, _
                                        ByVal allowRecoveryRetry As Boolean, _
                                        ByRef failureNumber As Long, _
                                        ByRef failureSource As String, _
                                        ByRef failureDescription As String) As Boolean
    failureNumber = 0
    failureSource = vbNullString
    failureDescription = vbNullString

    On Error GoTo failed

    Dim params As New Dictionary
    params.Add "script", scriptId

    ' Removal is idempotent for wrapper purposes: if an ambiguous first attempt actually
    ' succeeded, a retry can legitimately return "no such script", which is treated below
    ' as confirmation that the preload is absent.
    Dim strRes As String
    strRes = ExecuteBiDiCommand("script.removePreloadScript", params, True, _
                                allowAmbiguousRetry:=True, _
                                allowRecoveryRetry:=allowRecoveryRetry, _
                                allowContextRetarget:=False)

    Dim json As Object
    Set json = WebJsonConverter.ParseJson(strRes)
    If json Is Nothing Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:Protocol:script.removePreloadScript", _
                  "script.removePreloadScript returned malformed JSON."
    End If

    Dim errType As String
    If TryGetScalarTextField(json, "error", errType) Then
        If StrComp(LCase$(errType), "no such script", vbBinaryCompare) = 0 Then
            TryRemovePreloadScript = True
            Exit Function
        End If
    End If

    Call ValidateProtocolResponse(strRes, "script.removePreloadScript")
    TryRemovePreloadScript = True
    Exit Function

failed:
    failureNumber = Err.Number
    failureSource = Err.source
    failureDescription = Err.description
    Err.Clear
End Function

' Shutdown cleanup removes each known active preload, then leaves a higher-generation inert
' suppressor in the browser session. Suppressors are intentionally not removed during wrapper
' shutdown: they are the containment mechanism for any older preload whose script ID was lost.
' The browser session itself destroys all preload scripts when WebDriver ends.
Private Function ReleaseAllAutoClickersBestEffort() As Long
    EnsureAutoClickerRegistry

    Dim work As New Dictionary
    Dim key As Variant
    For Each key In m_autoClickerScriptIds.keys
        If Not work.Exists(CStr(key)) Then work.Add CStr(key), True
    Next key
    For Each key In m_autoClickerContainmentRisks.keys
        If Not work.Exists(CStr(key)) Then work.Add CStr(key), True
    Next key

    For Each key In work.keys
        Dim registrationKey As String
        registrationKey = CStr(key)

        Dim removalFailed As Boolean
        removalFailed = False
        If m_autoClickerScriptIds.Exists(registrationKey) Then
            Dim activeId As String
            activeId = CStr(m_autoClickerScriptIds(registrationKey))

            Dim removeErrNum As Long
            Dim removeErrSource As String
            Dim removeErrDesc As String
            If TryRemovePreloadScript(activeId, False, removeErrNum, removeErrSource, removeErrDesc) Then
                RemoveTrackedAutoClickerRegistration registrationKey
            Else
                removalFailed = True
                If m_debugMode Then
                    Debug.Print "BiDi CRITICAL: AutoClicker tracked preload cleanup could not be confirmed. " & _
                                AutoClickerLocatorSummary(registrationKey) & " | ID=" & activeId & _
                                AppendErrorDescription(Replace(Replace(removeErrDesc, vbCr, " "), vbLf, " "))
                End If
            End If
        End If

        Dim suppressorId As String
        Dim suppressErrNum As Long
        Dim suppressErrSource As String
        Dim suppressErrDesc As String
        If Not TryInstallAutoClickerSuppressor(registrationKey, suppressorId, _
                                               suppressErrNum, suppressErrSource, suppressErrDesc) Then
            ReleaseAllAutoClickersBestEffort = ReleaseAllAutoClickersBestEffort + 1
        ElseIf removalFailed Then
            ReleaseAllAutoClickersBestEffort = ReleaseAllAutoClickersBestEffort + 1
        End If
    Next key
End Function

Private Sub ResetDiscoveryBodyRunState()
    m_bodyCaptureRequested = False
    m_bodyCaptureActive = False
    m_bodyCaptureUnavailableReason = vbNullString
    m_bodyCollectorContextId = vbNullString
    Set m_bodyCandidates = Nothing
    Set m_bodyCandidateCountByKey = Nothing
    Set m_bodySkipSummary = Nothing
    m_bodyCandidateSeq = 0
    Set m_bodyEvidenceById = Nothing
    Set m_bodyWaitSpans = Nothing

    m_requestBodyCaptureRequested = False
    m_requestBodyCaptureActive = False
    m_requestBodyCaptureUnavailableReason = vbNullString
    m_requestBodyCollectorContextId = vbNullString
    Set m_requestBodyCandidates = Nothing
    Set m_requestBodyCandidateCountByKey = Nothing
    Set m_requestBodySkipSummary = Nothing
End Sub

Public Sub AddBodyCapturePattern(ByVal keyPattern As String)
    If Len(Trim$(keyPattern)) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:AddBodyCapturePattern", "keyPattern is empty."
    End If

    If m_bodyCapturePatterns Is Nothing Then Set m_bodyCapturePatterns = New Collection
    m_bodyCapturePatterns.Add keyPattern
End Sub

Public Sub ClearBodyCapturePatterns()
    Set m_bodyCapturePatterns = New Collection
End Sub

Private Function HasExplicitBodyCapturePatterns() As Boolean
    If m_bodyCapturePatterns Is Nothing Then Exit Function
    HasExplicitBodyCapturePatterns = (m_bodyCapturePatterns.Count > 0)
End Function

Private Function BodyCapturePatternsSummary() As String
    If Not HasExplicitBodyCapturePatterns() Then
        BodyCapturePatternsSummary = "(top-context same-site-json default)"
        Exit Function
    End If

    Dim result As String
    Dim pat As Variant
    For Each pat In m_bodyCapturePatterns
        If Len(result) > 0 Then result = result & ";"
        result = result & CStr(pat)
        If Len(result) > 400 Then
            result = Left$(result, 400) & "..."
            Exit For
        End If
    Next pat
    BodyCapturePatternsSummary = result
End Function

Private Function BodyCapturePatternMatches(ByVal normalizedKey As String) As Boolean
    If Not HasExplicitBodyCapturePatterns() Then Exit Function

    Dim pat As Variant
    For Each pat In m_bodyCapturePatterns
        If UrlMatchesPattern(normalizedKey, CStr(pat)) Then
            BodyCapturePatternMatches = True
            Exit Function
        End If
    Next pat
End Function

Private Function GetRequestHeaderValue(ByVal reqObj As Object, _
                                       ByVal headerNameWanted As String) As String
    On Error GoTo CleanFail
    If reqObj Is Nothing Then Exit Function
    Dim headersObj As Object
    If Not TryGetObjectField(reqObj, "headers", headersObj) Then Exit Function

    Dim hdr As Variant
    For Each hdr In headersObj
        If IsObject(hdr) Then
            Dim headerName As String
            headerName = GetPathString(hdr, "name")
            If StrComp(headerName, headerNameWanted, vbTextCompare) = 0 Then
                Dim valObj As Object
                Set valObj = GetPathObject(hdr, "value")
                If Not valObj Is Nothing Then
                    GetRequestHeaderValue = GetPathString(valObj, "value")
                End If
                Exit Function
            End If
        End If
    Next hdr
CleanFail:
End Function

Private Function DefaultBodySiteScopeAllows(ByVal reqObj As Object, _
                                            ByVal eventContext As String, _
                                            ByVal expectedTopContext As String, _
                                            ByRef scopeReason As String, _
                                            Optional ByRef rawText As String = vbNullString) As Boolean
    ' Sec-Fetch-Site is relative to the initiator, not to the top-level page. A third-party iframe
    ' can therefore make a same-origin request to itself. Default BODY STORE capture also requires
    ' the network event to belong to the recorder's top-level browsing context.
    If Len(eventContext) = 0 Or Len(expectedTopContext) = 0 Then
        scopeReason = "context-unknown"
        Exit Function
    End If
    If StrComp(eventContext, expectedTopContext, vbBinaryCompare) <> 0 Then
        scopeReason = "child-context"
        Exit Function
    End If

    Dim secFetchSite As String
    If Len(rawText) > 0 Then
        If Not TryReadRawRequestHeader(rawText, "sec-fetch-site", secFetchSite) Then
            secFetchSite = GetRequestHeaderValue(reqObj, "sec-fetch-site")
        End If
    Else
        secFetchSite = GetRequestHeaderValue(reqObj, "sec-fetch-site")
    End If
    secFetchSite = LCase$(Trim$(secFetchSite))

    Select Case secFetchSite
        Case "same-origin", "same-site", "none"
            DefaultBodySiteScopeAllows = True
        Case "cross-site"
            scopeReason = "cross-site"
        Case Else
            ' Privacy-safe fallback: missing Fetch Metadata must not silently broaden capture.
            ' Users can intentionally opt in with AddBodyCapturePattern.
            scopeReason = "site-unknown"
    End Select
End Function

Private Function BodyCaptureScopeAllows(ByVal reqObj As Object, _
                                        ByVal normalizedKey As String, _
                                        ByVal eventContext As String, _
                                        ByVal expectedTopContext As String, _
                                        ByRef scopeReason As String, _
                                        Optional ByRef rawText As String = vbNullString) As Boolean
    scopeReason = vbNullString

    ' Explicit patterns intentionally bypass the default log-side scope check; actual getData
    ' availability still depends on what the browser-side collector retained. With no patterns,
    ' require top-level context + Fetch Metadata.
    If HasExplicitBodyCapturePatterns() Then
        If BodyCapturePatternMatches(normalizedKey) Then
            BodyCaptureScopeAllows = True
        Else
            scopeReason = "pattern"
        End If
        Exit Function
    End If

    BodyCaptureScopeAllows = DefaultBodySiteScopeAllows(reqObj, eventContext, expectedTopContext, scopeReason, rawText)
End Function

Private Function TryCreateNetworkDataCollector(ByVal dataType As String, _
                                               ByVal contextId As String, _
                                               ByRef collectorId As String, _
                                               ByRef failureReason As String) As Boolean
    collectorId = vbNullString
    failureReason = vbNullString

    Dim params As New Dictionary
    Dim dataTypes As New Collection
    Dim contexts As New Collection
    dataTypes.Add dataType
    contexts.Add contextId
    params.Add "dataTypes", dataTypes
    params.Add "maxEncodedDataSize", DEFAULT_MAX_COLLECTED_BODY_SIZE
    params.Add "contexts", contexts

    Dim rawRes As String
    Dim parsed As Object
    Dim errNum As Long
    Dim errDesc As String

    On Error Resume Next
    rawRes = ExecuteBiDiCommand("network.addDataCollector", params, True, _
                                allowAmbiguousRetry:=False, _
                                allowRecoveryRetry:=False, _
                                allowContextRetarget:=False, _
                                commandTimeoutMs:=BODY_GETDATA_TIMEOUT_MS)
    errNum = Err.Number
    errDesc = Err.description
    Err.Clear
    If errNum = 0 Then Set parsed = ValidateProtocolResponse(rawRes, "network.addDataCollector")
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.description
        Err.Clear
    End If
    On Error GoTo 0

    If errNum <> 0 Or parsed Is Nothing Then
        If Len(errDesc) = 0 Then errDesc = "network.addDataCollector did not return a usable response."
        failureReason = CompactBodyDiagnostic(errDesc)
        Exit Function
    End If

    collectorId = GetPathString(parsed, "result.collector")
    If Len(collectorId) = 0 Then
        failureReason = "network.addDataCollector returned no collector id."
        Exit Function
    End If

    TryCreateNetworkDataCollector = True
End Function

Private Function TryRemoveDataCollectorById(ByVal collectorId As String, _
                                            ByRef failureReason As String) As Boolean
    failureReason = vbNullString
    If Len(collectorId) = 0 Then
        TryRemoveDataCollectorById = True
        Exit Function
    End If

    If socket_ Is Nothing Then
        failureReason = "socket unavailable"
        Exit Function
    End If
    If socket_.state <> StateConnected Then
        failureReason = "socket not connected"
        Exit Function
    End If

    Dim params As New Dictionary
    params.Add "collector", collectorId

    Dim rawRes As String
    Dim parsed As Object
    Dim errNum As Long
    Dim errDesc As String

    On Error Resume Next
    rawRes = ExecuteBiDiCommand("network.removeDataCollector", params, True, _
                                allowAmbiguousRetry:=False, _
                                allowRecoveryRetry:=False, _
                                allowContextRetarget:=False, _
                                commandTimeoutMs:=BODY_GETDATA_TIMEOUT_MS)
    errNum = Err.Number
    errDesc = Err.description
    Err.Clear
    If errNum = 0 Then Set parsed = ValidateProtocolResponse(rawRes, "network.removeDataCollector")
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.description
        Err.Clear
    End If
    On Error GoTo 0

    If errNum = 0 And Not parsed Is Nothing Then
        TryRemoveDataCollectorById = True
        Exit Function
    End If

    ' If the remote end already forgot the collector, cleanup is effectively complete.
    If InStr(1, LCase$(errDesc), "no such network collector", vbBinaryCompare) > 0 Then
        TryRemoveDataCollectorById = True
        Exit Function
    End If

    If Len(errDesc) = 0 Then errDesc = "network.removeDataCollector cleanup was not confirmed."
    failureReason = CompactBodyDiagnostic(errDesc)
End Function

Private Function ReleaseBodyDataCollectorBestEffort(ByRef failureReason As String) As Boolean
    failureReason = vbNullString
    ReleaseBodyDataCollectorBestEffort = True

    If Len(m_bodyCollectorId) = 0 Then
        m_bodyCollectorCleanupRequired = False
        m_bodyCaptureActive = False
        Exit Function
    End If

    If TryRemoveDataCollectorById(m_bodyCollectorId, failureReason) Then
        m_bodyCollectorId = vbNullString
        m_bodyCollectorContextId = vbNullString
        m_bodyCollectorCleanupRequired = False
        m_bodyCaptureActive = False
        Exit Function
    End If

    m_bodyCollectorCleanupRequired = True
    m_bodyCaptureActive = False
    ReleaseBodyDataCollectorBestEffort = False
End Function

Private Function ReleaseRequestBodyDataCollectorBestEffort(ByRef failureReason As String) As Boolean
    failureReason = vbNullString
    ReleaseRequestBodyDataCollectorBestEffort = True

    If Len(m_requestBodyCollectorId) = 0 Then
        m_requestBodyCollectorCleanupRequired = False
        m_requestBodyCaptureActive = False
        Exit Function
    End If

    If TryRemoveDataCollectorById(m_requestBodyCollectorId, failureReason) Then
        m_requestBodyCollectorId = vbNullString
        m_requestBodyCollectorContextId = vbNullString
        m_requestBodyCollectorCleanupRequired = False
        m_requestBodyCaptureActive = False
        Exit Function
    End If

    m_requestBodyCollectorCleanupRequired = True
    m_requestBodyCaptureActive = False
    ReleaseRequestBodyDataCollectorBestEffort = False
End Function


Public Function ProbeNetworkDataCollection(ByVal dataType As String, _
                                           Optional ByVal contextId As String = "") As Boolean
    dataType = LCase$(Trim$(dataType))
    If dataType <> "response" And dataType <> "request" Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:ProbeNetworkDataCollection", _
                  "dataType must be 'response' or 'request'."
    End If

    If m_isProcessingQueue Or m_waitStackDepth > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:ProbeNetworkDataCollection", _
                  "Run the probe only outside event dispatch and SPA waits."
    End If

    Dim targetCtx As String
    targetCtx = ResolveTargetContext(contextId)

    Dim collectorId As String
    Dim failureReason As String
    If Not TryCreateNetworkDataCollector(dataType, targetCtx, collectorId, failureReason) Then
        If m_debugMode Then Debug.Print "BiDi Body Probe: " & dataType & " collector unavailable. " & failureReason
        Exit Function
    End If

    Dim cleanupFailure As String
    If Not TryRemoveDataCollectorById(collectorId, cleanupFailure) Then
        ' Preserve the issued id so Shutdown/next start can retry cleanup rather than leaking it.
        If dataType = "request" Then
            m_requestBodyCollectorId = collectorId
            m_requestBodyCollectorContextId = targetCtx
            m_requestBodyCollectorCleanupRequired = True
        Else
            m_bodyCollectorId = collectorId
            m_bodyCollectorContextId = targetCtx
            m_bodyCollectorCleanupRequired = True
        End If
        If m_debugMode Then Debug.Print "BiDi Body Probe: " & dataType & " collector created, cleanup unconfirmed. " & cleanupFailure
        Exit Function
    End If

    ProbeNetworkDataCollection = True
    If m_debugMode Then Debug.Print "BiDi Body Probe: network.addDataCollector(" & dataType & ") supported."
End Function

Private Sub BumpBodySkipSummaryCore(ByRef summary As Dictionary, _
                                    ByVal reason As String, _
                                    ByVal method As String, _
                                    ByVal normalizedKey As String, _
                                    ByVal mime As String, _
                                    ByVal requestId As String)
    If summary Is Nothing Then Set summary = New Dictionary

    Dim summaryKey As String
    summaryKey = LCase$(reason) & "|" & UCase$(method) & "|" & LCase$(normalizedKey) & "|" & LCase$(mime)

    Dim Item As Dictionary
    If summary.Exists(summaryKey) Then
        Set Item = summary(summaryKey)
        Item("count") = CLng(Item("count")) + 1
        Exit Sub
    End If

    Set Item = New Dictionary
    Item.Add "reason", reason
    Item.Add "method", method
    Item.Add "key", normalizedKey
    Item.Add "mime", mime
    Item.Add "firstId", requestId
    Item.Add "count", 1
    summary.Add summaryKey, Item
End Sub

Private Sub BumpBodySkipSummary(ByVal reason As String, _
                                ByVal method As String, _
                                ByVal normalizedKey As String, _
                                ByVal mime As String, _
                                ByVal requestId As String)
    BumpBodySkipSummaryCore m_bodySkipSummary, reason, method, normalizedKey, mime, requestId
End Sub

Private Sub ConsiderResponseBodyCandidate(ByVal params As Object, _
                                          ByVal responseObj As Object, _
                                          ByVal mime As String, _
                                          ByVal responseUrl As String, _
                                          ByVal requestId As String, _
                                          ByVal statusText As String, _
                                          Optional ByRef rawText As String = vbNullString)
    If Not m_bodyCaptureActive Then Exit Sub
    If InStr(1, LCase$(mime), "json", vbBinaryCompare) = 0 Then Exit Sub

    Dim normalizedKey As String
    normalizedKey = NormalizeEndpointKey(responseUrl)

    Dim reqObj As Object
    Set reqObj = GetPathObject(params, "request")

    Dim scopeReason As String
    Dim responseContext As String
    responseContext = GetPathString(params, "context")
    If Not BodyCaptureScopeAllows(reqObj, normalizedKey, responseContext, m_bodyCollectorContextId, scopeReason, rawText) Then
        Dim skippedMethod As String
        skippedMethod = GetPathString(params, "request.method")
        If Len(skippedMethod) = 0 Then skippedMethod = "?"
        BumpBodySkipSummary scopeReason, skippedMethod, normalizedKey, mime, requestId
        Exit Sub
    End If

    Dim method As String
    method = GetPathString(params, "request.method")
    If Len(method) = 0 Then method = "?"

    Dim redirectCount As Long
    Dim redirectText As String
    redirectText = GetPathString(params, "redirectCount")
    If Len(redirectText) > 0 And IsNumeric(redirectText) Then redirectCount = CLng(redirectText)
    If redirectCount > 0 Then
        BumpBodySkipSummary "redirect", method, normalizedKey, mime, requestId
        Exit Sub
    End If

    Dim bodySizeKnown As Boolean
    Dim bodySize As Double
    If responseObj.Exists("bodySize") Then
        If Not IsObject(responseObj("bodySize")) And Not IsNull(responseObj("bodySize")) Then
            If IsNumeric(responseObj("bodySize")) Then
                bodySize = CDbl(responseObj("bodySize"))
                bodySizeKnown = True
            End If
        End If
    End If

    If bodySizeKnown Then
        If bodySize > CDbl(DEFAULT_MAX_COLLECTED_BODY_SIZE) Then
            BumpBodySkipSummary "oversize", method, normalizedKey, mime, requestId
            Exit Sub
        End If
    End If

    If m_bodyCandidates Is Nothing Then Set m_bodyCandidates = New Collection
    If m_bodyCandidateCountByKey Is Nothing Then Set m_bodyCandidateCountByKey = New Dictionary

    Dim candidateKey As String
    candidateKey = UCase$(method) & "|" & BodyCaptureIdentityUrl(responseUrl) & "|" & LCase$(mime)

    Dim acceptedForKey As Long
    If m_bodyCandidateCountByKey.Exists(candidateKey) Then acceptedForKey = CLng(m_bodyCandidateCountByKey(candidateKey))
    If acceptedForKey >= MAX_BODY_PER_KEY Then
        BumpBodySkipSummary "cap", method, normalizedKey, mime, requestId
        Exit Sub
    End If

    If m_bodyCandidates.Count >= MAX_BODY_CANDIDATE_INDEX Then
        BumpBodySkipSummary "index-cap", method, normalizedKey, mime, requestId
        Exit Sub
    End If

    Dim candidate As New Dictionary
    candidate.Add "requestId", requestId
    candidate.Add "method", method
    candidate.Add "key", normalizedKey
    candidate.Add "mime", mime
    candidate.Add "status", statusText
    candidate.Add "bodySizeKnown", bodySizeKnown
    candidate.Add "bodySize", bodySize
    m_bodyCandidateSeq = m_bodyCandidateSeq + 1
    candidate.Add "seq", m_bodyCandidateSeq
    candidate.Add "at", EventArrivalRelSec()
    candidate.Add "explicit", BodyCapturePatternMatches(normalizedKey)
    m_bodyCandidates.Add candidate

    If m_bodyCandidateCountByKey.Exists(candidateKey) Then
        m_bodyCandidateCountByKey(candidateKey) = CLng(m_bodyCandidateCountByKey(candidateKey)) + 1
    Else
        m_bodyCandidateCountByKey.Add candidateKey, 1
    End If
End Sub

Private Function GetRequestContentType(ByVal reqObj As Object) As String
    GetRequestContentType = GetRequestHeaderValue(reqObj, "content-type")
End Function

Private Sub BumpRequestBodySkipSummary(ByVal reason As String, _
                                       ByVal method As String, _
                                       ByVal normalizedKey As String, _
                                       ByVal contentType As String, _
                                       ByVal requestId As String)
    BumpBodySkipSummaryCore m_requestBodySkipSummary, reason, method, normalizedKey, contentType, requestId
End Sub

Private Sub ConsiderRequestBodyCandidate(ByVal params As Object, _
                                         ByVal reqObj As Object, _
                                         ByVal reqUrl As String, _
                                         ByVal requestId As String, _
                                         ByVal method As String, _
                                         Optional ByRef rawText As String = vbNullString)
    If Not m_requestBodyCaptureActive Then Exit Sub

    Dim normalizedKey As String
    normalizedKey = NormalizeEndpointKey(reqUrl)

    Dim contentType As String
    contentType = GetRequestContentType(reqObj)
    If InStr(1, LCase$(contentType), "json", vbBinaryCompare) = 0 Then Exit Sub

    Dim scopeReason As String
    Dim requestContext As String
    requestContext = GetPathString(params, "context")
    If Not BodyCaptureScopeAllows(reqObj, normalizedKey, requestContext, m_requestBodyCollectorContextId, scopeReason, rawText) Then
        BumpRequestBodySkipSummary scopeReason, method, normalizedKey, contentType, requestId
        Exit Sub
    End If

    Dim redirectCount As Long
    Dim redirectText As String
    redirectText = GetPathString(params, "redirectCount")
    If Len(redirectText) > 0 And IsNumeric(redirectText) Then redirectCount = CLng(redirectText)
    If redirectCount > 0 Then
        BumpRequestBodySkipSummary "redirect", method, normalizedKey, contentType, requestId
        Exit Sub
    End If

    Dim bodySizeKnown As Boolean
    Dim bodySize As Double
    If reqObj.Exists("bodySize") Then
        If Not IsObject(reqObj("bodySize")) And Not IsNull(reqObj("bodySize")) Then
            If IsNumeric(reqObj("bodySize")) Then
                bodySize = CDbl(reqObj("bodySize"))
                bodySizeKnown = True
            End If
        End If
    End If

    If bodySizeKnown Then
        If bodySize <= 0 Then Exit Sub
        If bodySize > CDbl(DEFAULT_MAX_COLLECTED_BODY_SIZE) Then
            BumpRequestBodySkipSummary "oversize", method, normalizedKey, contentType, requestId
            Exit Sub
        End If
    End If

    If m_requestBodyCandidates Is Nothing Then Set m_requestBodyCandidates = New Collection
    If m_requestBodyCandidateCountByKey Is Nothing Then Set m_requestBodyCandidateCountByKey = New Dictionary

    Dim candidateKey As String
    candidateKey = UCase$(method) & "|" & BodyCaptureIdentityUrl(reqUrl) & "|" & LCase$(contentType)

    Dim acceptedForKey As Long
    If m_requestBodyCandidateCountByKey.Exists(candidateKey) Then acceptedForKey = CLng(m_requestBodyCandidateCountByKey(candidateKey))
    If acceptedForKey >= MAX_BODY_PER_KEY Then
        BumpRequestBodySkipSummary "cap", method, normalizedKey, contentType, requestId
        Exit Sub
    End If

    If m_requestBodyCandidates.Count >= MAX_BODY_CANDIDATE_INDEX Then
        BumpRequestBodySkipSummary "index-cap", method, normalizedKey, contentType, requestId
        Exit Sub
    End If

    Dim candidate As New Dictionary
    candidate.Add "requestId", requestId
    candidate.Add "method", method
    candidate.Add "key", normalizedKey
    candidate.Add "mime", contentType
    candidate.Add "status", "-"
    candidate.Add "bodySizeKnown", bodySizeKnown
    candidate.Add "bodySize", bodySize
    m_bodyCandidateSeq = m_bodyCandidateSeq + 1
    candidate.Add "seq", m_bodyCandidateSeq
    candidate.Add "at", EventArrivalRelSec()
    candidate.Add "explicit", BodyCapturePatternMatches(normalizedKey)
    m_requestBodyCandidates.Add candidate

    If m_requestBodyCandidateCountByKey.Exists(candidateKey) Then
        m_requestBodyCandidateCountByKey(candidateKey) = CLng(m_requestBodyCandidateCountByKey(candidateKey)) + 1
    Else
        m_requestBodyCandidateCountByKey.Add candidateKey, 1
    End If
End Sub

Private Function CompactBodyDiagnostic(ByVal Value As String) As String
    Dim s As String
    s = Replace(Value, vbCr, " ")
    s = Replace(s, vbLf, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    If Len(s) > 240 Then s = Left$(s, 240) & "..."
    CompactBodyDiagnostic = s
End Function

Private Function TryGetCapturedBody(ByVal dataType As String, _
                                    ByVal collectorId As String, _
                                    ByVal candidate As Dictionary, _
                                    ByRef bodyText As String, _
                                    ByRef failureReason As String, _
                                    ByRef failureDetail As String) As Boolean
    bodyText = vbNullString
    failureReason = vbNullString
    failureDetail = vbNullString

    If Len(collectorId) = 0 Then
        failureReason = "collector-unavailable"
        Exit Function
    End If

    Dim params As New Dictionary
    params.Add "dataType", dataType
    params.Add "collector", collectorId
    params.Add "disown", True
    params.Add "request", CStr(candidate("requestId"))

    Dim rawRes As String
    Dim parsed As Object
    Dim errNum As Long
    Dim errDesc As String

    On Error Resume Next
    rawRes = ExecuteBiDiCommand("network.getData", params, True, _
                                allowAmbiguousRetry:=False, _
                                allowRecoveryRetry:=False, _
                                allowContextRetarget:=False, _
                                commandTimeoutMs:=BODY_GETDATA_TIMEOUT_MS)
    errNum = Err.Number
    errDesc = Err.description
    Err.Clear
    If errNum = 0 Then Set parsed = ValidateProtocolResponse(rawRes, "network.getData")
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.description
        Err.Clear
    End If
    On Error GoTo 0

    If errNum <> 0 Or parsed Is Nothing Then
        failureDetail = CompactBodyDiagnostic(errDesc)
        If errNum = 608 Then
            failureReason = "transport-oversize"
        ElseIf InStr(1, errDesc, "CommandCorrelationTimeout:", vbBinaryCompare) > 0 Then
            failureReason = "timeout"
        ElseIf InStr(1, LCase$(errDesc), "unavailable network data", vbBinaryCompare) > 0 Or _
               InStr(1, LCase$(errDesc), "no such network data", vbBinaryCompare) > 0 Then
            failureReason = "unavailable"
        Else
            failureReason = "protocol"
        End If
        Exit Function
    End If

    Dim bytesObj As Object
    Set bytesObj = GetPathObject(parsed, "result.bytes")
    If bytesObj Is Nothing Then
        failureReason = "invalid-result"
        failureDetail = "network.getData returned no result.bytes object."
        Exit Function
    End If

    Dim bytesType As String
    bytesType = GetPathString(bytesObj, "type")
    If StrComp(bytesType, "string", vbBinaryCompare) <> 0 Then
        failureReason = "non-text"
        failureDetail = "BytesValue type=" & IIf(Len(bytesType) > 0, bytesType, "(missing)")
        Exit Function
    End If

    Call TryGetScalarTextField(bytesObj, "value", bodyText)

    TryGetCapturedBody = True
End Function

Private Function TryGetCapturedResponseBody(ByVal candidate As Dictionary, _
                                            ByRef bodyText As String, _
                                            ByRef failureReason As String, _
                                            ByRef failureDetail As String) As Boolean
    TryGetCapturedResponseBody = TryGetCapturedBody( _
        "response", m_bodyCollectorId, candidate, bodyText, failureReason, failureDetail)
End Function

Private Function TryGetCapturedRequestBody(ByVal candidate As Dictionary, _
                                           ByRef bodyText As String, _
                                           ByRef failureReason As String, _
                                           ByRef failureDetail As String) As Boolean
    TryGetCapturedRequestBody = TryGetCapturedBody( _
        "request", m_requestBodyCollectorId, candidate, bodyText, failureReason, failureDetail)
End Function


Private Function AiJsonFirstNonWhitespacePos(ByVal Value As String) As Long
    Dim i As Long
    Dim ch As String

    For i = 1 To Len(Value)
        ch = Mid$(Value, i, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then
            AiJsonFirstNonWhitespacePos = i
            Exit Function
        End If
    Next i
End Function

Private Sub AiJsonSkipWhitespace(ByVal Value As String, ByRef pos As Long)
    Dim ch As String

    Do While pos <= Len(Value)
        ch = Mid$(Value, pos, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then Exit Do
        pos = pos + 1
    Loop
End Sub

Private Function AiJsonLooksLikeContainer(ByVal Value As String) As Boolean
    Dim pos As Long
    pos = AiJsonFirstNonWhitespacePos(Value)
    If pos = 0 Then Exit Function

    Dim ch As String
    ch = Mid$(Value, pos, 1)
    AiJsonLooksLikeContainer = (ch = "{" Or ch = "[")
End Function

Private Function TryParseAiJsonContainer(ByVal Value As String, _
                                         ByRef parsed As Object) As Boolean
    Set parsed = Nothing
    If Not AiJsonLooksLikeContainer(Value) Then Exit Function

    On Error Resume Next
    Set parsed = WebJsonConverter.ParseJson(Value)
    On Error GoTo 0

    TryParseAiJsonContainer = Not parsed Is Nothing
End Function

Private Function TryExtractAiJsonValue(ByVal Value As String, _
                                       ByVal startPos As Long, _
                                       ByRef jsonText As String, _
                                       ByRef nextPos As Long) As Boolean
    jsonText = vbNullString
    nextPos = startPos
    If startPos < 1 Or startPos > Len(Value) Then Exit Function

    Dim firstCh As String
    firstCh = Mid$(Value, startPos, 1)
    If firstCh <> "{" And firstCh <> "[" Then Exit Function

    Dim depth As Long
    Dim inString As Boolean
    Dim escaped As Boolean
    Dim i As Long
    Dim ch As String

    For i = startPos To Len(Value)
        ch = Mid$(Value, i, 1)

        If inString Then
            If escaped Then
                escaped = False
            ElseIf ch = "\" Then
                escaped = True
            ElseIf ch = Chr$(34) Then
                inString = False
            End If
        Else
            Select Case ch
                Case Chr$(34)
                    inString = True
                Case "{", "["
                    depth = depth + 1
                Case "}", "]"
                    depth = depth - 1
                    If depth = 0 Then
                        jsonText = Mid$(Value, startPos, i - startPos + 1)
                        nextPos = i + 1
                        TryExtractAiJsonValue = True
                        Exit Function
                    ElseIf depth < 0 Then
                        Exit Function
                    End If
            End Select
        End If
    Next i
End Function

Private Function TrySkipAiJsonLengthLine(ByVal Value As String, _
                                         ByRef pos As Long) As Boolean
    Dim scanPos As Long
    scanPos = pos

    Dim digitCount As Long
    Dim ch As String
    Do While scanPos <= Len(Value)
        ch = Mid$(Value, scanPos, 1)
        If ch < "0" Or ch > "9" Then Exit Do
        digitCount = digitCount + 1
        scanPos = scanPos + 1
    Loop
    If digitCount = 0 Then Exit Function

    Do While scanPos <= Len(Value)
        ch = Mid$(Value, scanPos, 1)
        If ch <> " " And ch <> vbTab Then Exit Do
        scanPos = scanPos + 1
    Loop

    If scanPos > Len(Value) Then Exit Function
    ch = Mid$(Value, scanPos, 1)
    If ch <> vbCr And ch <> vbLf Then Exit Function

    If ch = vbCr Then
        scanPos = scanPos + 1
        If scanPos <= Len(Value) Then
            If Mid$(Value, scanPos, 1) = vbLf Then scanPos = scanPos + 1
        End If
    Else
        scanPos = scanPos + 1
    End If

    pos = scanPos
    TrySkipAiJsonLengthLine = True
End Function

Private Function TryParseAiJsonFrameEnvelope(ByVal bodyText As String, _
                                             ByRef parsedEnvelope As Object) As Boolean
    Set parsedEnvelope = Nothing
    If Len(bodyText) = 0 Then Exit Function

    Dim pos As Long
    pos = 1
    AiJsonSkipWhitespace bodyText, pos

    Dim hadXssiPrefix As Boolean
    If pos + 3 <= Len(bodyText) Then
        If Mid$(bodyText, pos, 4) = ")]}'" Then
            hadXssiPrefix = True
            pos = pos + 4
            If pos <= Len(bodyText) Then
                If Mid$(bodyText, pos, 1) = "," Then pos = pos + 1
            End If
        End If
    End If

    AiJsonSkipWhitespace bodyText, pos

    Dim frames As New Collection
    Dim hadLengthPrefix As Boolean
    Dim frameText As String
    Dim nextPos As Long
    Dim frameObj As Object

    Do While pos <= Len(bodyText)
        AiJsonSkipWhitespace bodyText, pos
        If pos > Len(bodyText) Then Exit Do

        If TrySkipAiJsonLengthLine(bodyText, pos) Then
            hadLengthPrefix = True
            AiJsonSkipWhitespace bodyText, pos
        End If
        If pos > Len(bodyText) Then Exit Do

        If Mid$(bodyText, pos, 1) <> "{" And Mid$(bodyText, pos, 1) <> "[" Then Exit Do

        frameText = vbNullString
        nextPos = pos
        If Not TryExtractAiJsonValue(bodyText, pos, frameText, nextPos) Then Exit Do

        Set frameObj = Nothing
        If Not TryParseAiJsonContainer(frameText, frameObj) Then Exit Do
        frames.Add frameObj
        pos = nextPos
    Loop

    If frames.Count = 0 Then Exit Function
    If Not hadXssiPrefix And Not hadLengthPrefix And frames.Count = 1 Then Exit Function

    Dim envelope As New Dictionary
    envelope.Add "__ai_envelope__", "json-frames"
    envelope.Add "frameCount", frames.Count

    Dim framesValue As Variant
    Set framesValue = frames
    Call AssignValue(envelope, "frames", framesValue)

    Set parsedEnvelope = envelope
    TryParseAiJsonFrameEnvelope = True
End Function

Private Function TryParseEmbeddedAiJson(ByVal Value As String, _
                                        ByRef parsed As Object) As Boolean
    Set parsed = Nothing
    If Len(Value) < 2 Then Exit Function
    TryParseEmbeddedAiJson = TryParseAiJsonContainer(Value, parsed)
End Function

Private Function BuildAiNormalizedJsonObject(ByVal node As Object, _
                                             ByVal currentDepth As Long) As Object
    Dim nodeType As String
    nodeType = TypeName(node)

    ' Lossless normalization never drops values. At the recursion guard, preserve the parsed
    ' container unchanged rather than inserting an omission marker.
    If currentDepth >= BODY_AI_MAX_RECURSION_DEPTH Then
        Set BuildAiNormalizedJsonObject = node
        Exit Function
    End If

    If nodeType = "Dictionary" Then
        Dim normDict As New Dictionary
        Dim k As Variant
        For Each k In node.keys
            Dim dictValue As Variant
            Assign dictValue, node(k)

            If IsObject(dictValue) Then
                Dim dictChild As Object
                Set dictChild = dictValue
                Dim normDictChild As Object
                Set normDictChild = BuildAiNormalizedJsonObject(dictChild, currentDepth + 1)
                Dim normDictChildValue As Variant
                Set normDictChildValue = normDictChild
                Call AssignValue(normDict, CStr(k), normDictChildValue)
            ElseIf VarType(dictValue) = vbString Then
                Dim dictString As String
                dictString = CStr(dictValue)

                Dim dictEmbedded As Object
                If TryParseEmbeddedAiJson(dictString, dictEmbedded) Then
                    Dim normEmbeddedDict As Object
                    Set normEmbeddedDict = BuildAiNormalizedJsonObject(dictEmbedded, currentDepth + 1)

                    Dim embeddedDictMarker As Dictionary
                    Set embeddedDictMarker = New Dictionary
                    Dim embeddedDictValue As Variant
                    Set embeddedDictValue = normEmbeddedDict
                    Call AssignValue(embeddedDictMarker, "__ai_embedded_json__", embeddedDictValue)

                    Dim markerDictValue As Variant
                    Set markerDictValue = embeddedDictMarker
                    Call AssignValue(normDict, CStr(k), markerDictValue)
                Else
                    normDict(CStr(k)) = dictString
                End If
            Else
                normDict(CStr(k)) = dictValue
            End If
        Next k

        Set BuildAiNormalizedJsonObject = normDict
        Exit Function
    End If

    If nodeType = "Collection" Then
        Dim normList As New Collection
        Dim i As Long
        For i = 1 To node.Count
            Dim listValue As Variant
            Assign listValue, node(i)

            If IsObject(listValue) Then
                Dim listChild As Object
                Set listChild = listValue
                Dim normListChild As Object
                Set normListChild = BuildAiNormalizedJsonObject(listChild, currentDepth + 1)
                normList.Add normListChild
            ElseIf VarType(listValue) = vbString Then
                Dim listString As String
                listString = CStr(listValue)

                Dim listEmbedded As Object
                If TryParseEmbeddedAiJson(listString, listEmbedded) Then
                    Dim normEmbeddedList As Object
                    Set normEmbeddedList = BuildAiNormalizedJsonObject(listEmbedded, currentDepth + 1)

                    Dim embeddedListMarker As Dictionary
                    Set embeddedListMarker = New Dictionary
                    Dim embeddedListValue As Variant
                    Set embeddedListValue = normEmbeddedList
                    Call AssignValue(embeddedListMarker, "__ai_embedded_json__", embeddedListValue)
                    normList.Add embeddedListMarker
                Else
                    normList.Add listString
                End If
            Else
                normList.Add listValue
            End If
        Next i

        Set BuildAiNormalizedJsonObject = normList
        Exit Function
    End If

    ' Parsed JSON containers should be Dictionary/Collection. Preserve an unexpected object
    ' rather than replacing it with a lossy marker in this lossless path.
    Set BuildAiNormalizedJsonObject = node
End Function

Private Function TryNormalizeFramedJsonBodyForAi(ByVal bodyText As String, _
                                                  ByRef normalizedText As String) As Boolean
    normalizedText = vbNullString
    If Len(bodyText) = 0 Then Exit Function

    Dim parsedEnvelope As Object
    If Not TryParseAiJsonFrameEnvelope(bodyText, parsedEnvelope) Then Exit Function

    On Error GoTo NormalizeFailed
    Dim normalizedRoot As Object
    Set normalizedRoot = BuildAiNormalizedJsonObject(parsedEnvelope, 0)
    normalizedText = WebJsonConverter.ConvertToJson(normalizedRoot)
    TryNormalizeFramedJsonBodyForAi = True
    Exit Function

NormalizeFailed:
    normalizedText = vbNullString
End Function

Private Function BuildAiCompactedJsonObject(ByVal node As Object, _
                                            ByVal maxStringChars As Long, _
                                            ByVal maxArrayItems As Long, _
                                            ByVal maxObjectMembers As Long, _
                                            ByVal currentDepth As Long, _
                                            ByRef changed As Boolean) As Object
    Dim nodeType As String
    nodeType = TypeName(node)

    If currentDepth >= BODY_AI_MAX_RECURSION_DEPTH Then
        Dim depthMarker As New Dictionary
        depthMarker.Add "__ai_compact__", "maxDepth"
        changed = True
        Set BuildAiCompactedJsonObject = depthMarker
        Exit Function
    End If

    If nodeType = "Dictionary" Then
        Dim compactDict As New Dictionary
        Dim k As Variant
        Dim memberIndex As Long
        Dim omittedMembers As Long

        For Each k In node.keys
            memberIndex = memberIndex + 1
            If memberIndex > maxObjectMembers Then
                omittedMembers = omittedMembers + 1
                changed = True
            Else
                Dim dictValue As Variant
                Assign dictValue, node(k)

                If IsObject(dictValue) Then
                    Dim dictChild As Object
                    Set dictChild = dictValue
                    Dim compactDictChild As Object
                    Set compactDictChild = BuildAiCompactedJsonObject( _
                        dictChild, maxStringChars, maxArrayItems, maxObjectMembers, _
                        currentDepth + 1, changed)
                    Dim dictChildValue As Variant
                    Set dictChildValue = compactDictChild
                    Call AssignValue(compactDict, CStr(k), dictChildValue)
                ElseIf VarType(dictValue) = vbString Then
                    Dim dictString As String
                    dictString = CStr(dictValue)

                    Dim dictEmbedded As Object
                    If TryParseEmbeddedAiJson(dictString, dictEmbedded) Then
                        Dim compactEmbeddedDict As Object
                        Set compactEmbeddedDict = BuildAiCompactedJsonObject( _
                            dictEmbedded, maxStringChars, maxArrayItems, maxObjectMembers, _
                            currentDepth + 1, changed)

                        Dim embeddedDictMarker As Dictionary
                        Set embeddedDictMarker = New Dictionary
                        Dim embeddedDictValue As Variant
                        Set embeddedDictValue = compactEmbeddedDict
                        Call AssignValue(embeddedDictMarker, "__ai_embedded_json__", embeddedDictValue)

                        Dim markerDictValue As Variant
                        Set markerDictValue = embeddedDictMarker
                        Call AssignValue(compactDict, CStr(k), markerDictValue)
                        changed = True
                    ElseIf Len(dictString) > maxStringChars Then
                        compactDict(CStr(k)) = "<LONG_STRING len=" & Len(dictString) & ">"
                        changed = True
                    Else
                        compactDict(CStr(k)) = dictString
                    End If
                Else
                    compactDict(CStr(k)) = dictValue
                End If
            End If
        Next k

        If omittedMembers > 0 Then
            Dim omittedKey As String
            omittedKey = "__ai_omitted_members"
            Do While compactDict.Exists(omittedKey)
                omittedKey = omittedKey & "_"
            Loop
            compactDict.Add omittedKey, omittedMembers
        End If

        Set BuildAiCompactedJsonObject = compactDict
        Exit Function
    End If

    If nodeType = "Collection" Then
        Dim compactList As New Collection
        Dim keepCount As Long
        keepCount = node.Count
        If keepCount > maxArrayItems Then keepCount = maxArrayItems

        Dim i As Long
        For i = 1 To keepCount
            Dim listValue As Variant
            Assign listValue, node(i)

            If IsObject(listValue) Then
                Dim listChild As Object
                Set listChild = listValue
                Dim compactListChild As Object
                Set compactListChild = BuildAiCompactedJsonObject( _
                    listChild, maxStringChars, maxArrayItems, maxObjectMembers, _
                    currentDepth + 1, changed)
                compactList.Add compactListChild
            ElseIf VarType(listValue) = vbString Then
                Dim listString As String
                listString = CStr(listValue)

                Dim listEmbedded As Object
                If TryParseEmbeddedAiJson(listString, listEmbedded) Then
                    Dim compactEmbeddedList As Object
                    Set compactEmbeddedList = BuildAiCompactedJsonObject( _
                        listEmbedded, maxStringChars, maxArrayItems, maxObjectMembers, _
                        currentDepth + 1, changed)

                    Dim embeddedListMarker As Dictionary
                    Set embeddedListMarker = New Dictionary
                    Dim embeddedListValue As Variant
                    Set embeddedListValue = compactEmbeddedList
                    Call AssignValue(embeddedListMarker, "__ai_embedded_json__", embeddedListValue)
                    compactList.Add embeddedListMarker
                    changed = True
                ElseIf Len(listString) > maxStringChars Then
                    compactList.Add "<LONG_STRING len=" & Len(listString) & ">"
                    changed = True
                Else
                    compactList.Add listString
                End If
            Else
                compactList.Add listValue
            End If
        Next i

        If node.Count > keepCount Then
            Dim arrayMarker As New Dictionary
            arrayMarker.Add "__ai_omitted_items", node.Count - keepCount
            compactList.Add arrayMarker
            changed = True
        End If

        Set BuildAiCompactedJsonObject = compactList
        Exit Function
    End If

    Dim objectMarker As New Dictionary
    objectMarker.Add "__ai_compact__", "unsupportedObject:" & nodeType
    changed = True
    Set BuildAiCompactedJsonObject = objectMarker
End Function

Private Function TryCompactJsonBodyForAi(ByVal bodyText As String, _
                                         ByVal maxStringChars As Long, _
                                         ByVal maxArrayItems As Long, _
                                         ByVal maxObjectMembers As Long, _
                                         ByRef compactedText As String, _
                                         ByRef changed As Boolean, _
                                         ByRef normalizedEnvelope As Boolean) As Boolean
    compactedText = vbNullString
    changed = False
    normalizedEnvelope = False
    If Len(bodyText) = 0 Then Exit Function

    Dim parsed As Object

    On Error Resume Next
    Set parsed = WebJsonConverter.ParseJson(bodyText)
    On Error GoTo 0

    If parsed Is Nothing Then
        If TryParseAiJsonFrameEnvelope(bodyText, parsed) Then
            normalizedEnvelope = True
        Else
            Exit Function
        End If
    End If

    Dim compactedRoot As Object
    On Error GoTo CompactFailed
    Set compactedRoot = BuildAiCompactedJsonObject( _
        parsed, maxStringChars, maxArrayItems, maxObjectMembers, 0, changed)

    compactedText = WebJsonConverter.ConvertToJson(compactedRoot)
    TryCompactJsonBodyForAi = True
    Exit Function

CompactFailed:
    compactedText = vbNullString
    changed = False
End Function

Private Function CompactBodyForAiLog(ByVal bodyText As String, _
                                     ByRef wasCompacted As Boolean, _
                                     ByRef wasNormalized As Boolean) As String
    wasCompacted = False
    wasNormalized = False
    CompactBodyForAiLog = bodyText
    If Len(bodyText) = 0 Then Exit Function

    ' Small payloads are already cheap to log. For framed/XSSI JSON, normalize the envelope
    ' and expand embedded JSON losslessly, but do NOT sample arrays/objects or replace strings.
    ' A half-cap source threshold leaves headroom for the canonical envelope to grow.
    If Len(bodyText) <= BODY_AI_LOSSLESS_SOURCE_MAX_CHARS Then
        Dim normalizedText As String
        If TryNormalizeFramedJsonBodyForAi(bodyText, normalizedText) Then
            If Len(normalizedText) <= DEFAULT_MAX_LOGGED_BODY_CHARS Then
                CompactBodyForAiLog = normalizedText
                wasNormalized = True
                Exit Function
            End If
        Else
            ' Ordinary small JSON/non-framed text remains byte-for-byte as retrieved.
            Exit Function
        End If
    End If

    Dim compactedText As String
    Dim changed As Boolean
    Dim normalizedEnvelope As Boolean

    If TryCompactJsonBodyForAi(bodyText, _
                               BODY_AI_MAX_STRING_CHARS, _
                               BODY_AI_MAX_ARRAY_ITEMS, _
                               BODY_AI_MAX_OBJECT_MEMBERS, _
                               compactedText, changed, normalizedEnvelope) Then
        ' Large framed/XSSI JSON is normalized and structurally compacted. Ordinary JSON adopts
        ' compaction only when it actually reduces the logged representation.
        If normalizedEnvelope Then
            CompactBodyForAiLog = compactedText
            wasNormalized = True
            wasCompacted = changed
        ElseIf changed And Len(compactedText) < Len(bodyText) Then
            CompactBodyForAiLog = compactedText
            wasCompacted = True
        End If
    End If

    If Len(CompactBodyForAiLog) <= DEFAULT_MAX_LOGGED_BODY_CHARS Then Exit Function

    Dim strictText As String
    Dim strictChanged As Boolean
    Dim strictNormalized As Boolean
    If TryCompactJsonBodyForAi(bodyText, _
                               BODY_AI_STRICT_MAX_STRING_CHARS, _
                               BODY_AI_STRICT_MAX_ARRAY_ITEMS, _
                               BODY_AI_STRICT_MAX_OBJECT_MEMBERS, _
                               strictText, strictChanged, strictNormalized) Then
        If Len(strictText) < Len(CompactBodyForAiLog) Then
            CompactBodyForAiLog = strictText
            wasCompacted = (wasCompacted Or strictChanged)
            If strictNormalized Then wasNormalized = True
        End If
    End If
End Function

Private Function BodyStoreSkipCount(ByVal lineText As String) As Long
    Const COUNT_MARKER As String = " | count="
    Dim startPos As Long
    Dim endPos As Long
    Dim token As String

    startPos = InStr(1, lineText, COUNT_MARKER, vbBinaryCompare)
    If startPos = 0 Then
        BodyStoreSkipCount = 1
        Exit Function
    End If

    startPos = startPos + Len(COUNT_MARKER)
    endPos = InStr(startPos, lineText, " | ", vbBinaryCompare)
    If endPos = 0 Then
        token = Mid$(lineText, startPos)
    Else
        token = Mid$(lineText, startPos, endPos - startPos)
    End If

    If IsNumeric(token) Then
        BodyStoreSkipCount = CLng(token)
    Else
        BodyStoreSkipCount = 1
    End If
End Function

Private Function BodyStoreNumericField(ByVal lineText As String, ByVal fieldName As String) As Long
    Dim marker As String
    marker = " | " & fieldName & "="

    Dim startPos As Long
    startPos = InStr(1, lineText, marker, vbBinaryCompare)
    If startPos = 0 Then Exit Function

    startPos = startPos + Len(marker)
    Dim endPos As Long
    endPos = InStr(startPos, lineText, " | ", vbBinaryCompare)

    Dim token As String
    If endPos = 0 Then
        token = Mid$(lineText, startPos)
    Else
        token = Mid$(lineText, startPos, endPos - startPos)
    End If

    If IsNumeric(token) Then BodyStoreNumericField = CLng(token)
End Function

Private Sub AppendBodyStoreStats(ByVal output As Collection)
    If output Is Nothing Then Exit Sub

    Dim captured As Long
    Dim responseCaptured As Long
    Dim requestCaptured As Long
    Dim truncated As Long
    Dim normalized As Long
    Dim compacted As Long
    Dim sourceCharsTotal As Long
    Dim loggedCharsTotal As Long
    Dim miss As Long
    Dim missUnavailable As Long
    Dim skipCap As Long
    Dim skipUnselected As Long
    Dim skipRedirect As Long
    Dim skipOversize As Long
    Dim skipScope As Long
    Dim skipOther As Long
    Dim disabled As Long
    Dim inBody As Boolean
    Dim Item As Variant
    Dim lineText As String
    Dim skipCount As Long

    For Each Item In output
        lineText = CStr(Item)

        If inBody Then
            If StrComp(lineText, "[/BODY]", vbBinaryCompare) = 0 Then inBody = False
        ElseIf InStr(1, lineText, "[BODY] RESPONSE |", vbBinaryCompare) = 1 Then
            captured = captured + 1
            responseCaptured = responseCaptured + 1
            If InStr(1, lineText, " | truncated=true", vbTextCompare) > 0 Then truncated = truncated + 1
            If InStr(1, lineText, " | normalized=true", vbTextCompare) > 0 Then normalized = normalized + 1
            If InStr(1, lineText, " | compacted=true", vbTextCompare) > 0 Then compacted = compacted + 1
            sourceCharsTotal = sourceCharsTotal + BodyStoreNumericField(lineText, "sourceChars")
            loggedCharsTotal = loggedCharsTotal + BodyStoreNumericField(lineText, "loggedChars")
            inBody = True
        ElseIf InStr(1, lineText, "[BODY] REQUEST |", vbBinaryCompare) = 1 Then
            captured = captured + 1
            requestCaptured = requestCaptured + 1
            If InStr(1, lineText, " | truncated=true", vbTextCompare) > 0 Then truncated = truncated + 1
            If InStr(1, lineText, " | normalized=true", vbTextCompare) > 0 Then normalized = normalized + 1
            If InStr(1, lineText, " | compacted=true", vbTextCompare) > 0 Then compacted = compacted + 1
            sourceCharsTotal = sourceCharsTotal + BodyStoreNumericField(lineText, "sourceChars")
            loggedCharsTotal = loggedCharsTotal + BodyStoreNumericField(lineText, "loggedChars")
            inBody = True
        ElseIf InStr(1, lineText, "[BODY-MISS]", vbBinaryCompare) = 1 Then
            miss = miss + 1
            If InStr(1, lineText, "reason=unavailable", vbTextCompare) > 0 Then _
                missUnavailable = missUnavailable + 1
        ElseIf InStr(1, lineText, "[BODY-SKIP]", vbBinaryCompare) = 1 Then
            skipCount = BodyStoreSkipCount(lineText)
            If InStr(1, lineText, "reason=unselected", vbTextCompare) > 0 Then
                skipUnselected = skipUnselected + skipCount
            ElseIf InStr(1, lineText, "reason=cap", vbTextCompare) > 0 Or _
                   InStr(1, lineText, "reason=index-cap", vbTextCompare) > 0 Then
                skipCap = skipCap + skipCount
            ElseIf InStr(1, lineText, "reason=redirect", vbTextCompare) > 0 Then
                skipRedirect = skipRedirect + skipCount
            ElseIf InStr(1, lineText, "reason=oversize", vbTextCompare) > 0 Then
                skipOversize = skipOversize + skipCount
            ElseIf InStr(1, lineText, "reason=cross-site", vbTextCompare) > 0 Or _
                   InStr(1, lineText, "reason=site-unknown", vbTextCompare) > 0 Or _
                   InStr(1, lineText, "reason=child-context", vbTextCompare) > 0 Or _
                   InStr(1, lineText, "reason=context-unknown", vbTextCompare) > 0 Or _
                   InStr(1, lineText, "reason=pattern", vbTextCompare) > 0 Then
                skipScope = skipScope + skipCount
            Else
                skipOther = skipOther + skipCount
            End If
        ElseIf InStr(1, lineText, "[BODY-DISABLED]", vbBinaryCompare) = 1 Then
            disabled = disabled + 1
        End If
    Next Item

    output.Add "[BODY-STATS] captured=" & CStr(captured) & _
               " | response=" & CStr(responseCaptured) & _
               " | request=" & CStr(requestCaptured) & _
               " | truncated=" & CStr(truncated) & _
               " | normalized=" & CStr(normalized) & _
               " | compacted=" & CStr(compacted) & _
               " | sourceChars=" & CStr(sourceCharsTotal) & _
               " | loggedChars=" & CStr(loggedCharsTotal) & _
               " | savedChars=" & CStr(sourceCharsTotal - loggedCharsTotal) & _
               " | miss=" & CStr(miss) & _
               " | missUnavailable=" & CStr(missUnavailable) & _
               " | skipCap=" & CStr(skipCap) & _
               " | skipUnselected=" & CStr(skipUnselected) & _
               " | skipRedirect=" & CStr(skipRedirect) & _
               " | skipOversize=" & CStr(skipOversize) & _
               " | skipScope=" & CStr(skipScope) & _
               " | skipOther=" & CStr(skipOther) & _
               " | disabled=" & CStr(disabled)
End Sub

Private Sub MarkBodyEvidence(ByVal rec As Variant, ByVal verdict As String)
    If UBound(rec) < 4 Then Exit Sub
    Dim rid As String: rid = CStr(rec(4))
    If Len(rid) = 0 Then Exit Sub
    If m_bodyEvidenceById Is Nothing Then Set m_bodyEvidenceById = New Dictionary
    If m_bodyEvidenceById.Exists(rid) Then
        If verdict = "SUSPECT" Then m_bodyEvidenceById(rid) = "suspect"
    ElseIf verdict = "SUSPECT" Then
        m_bodyEvidenceById.Add rid, "suspect"
    Else
        m_bodyEvidenceById.Add rid, "unresolved"
    End If
End Sub


Private Function BodyArrivedNearWait(ByVal atSec As Double) As Boolean
    If m_bodyWaitSpans Is Nothing Then Exit Function
    Dim span As Variant
    For Each span In m_bodyWaitSpans
        If atSec >= CDbl(span(0)) - BODY_PRE_WAIT_WINDOW_SEC And atSec <= CDbl(span(1)) Then
            BodyArrivedNearWait = True
            Exit Function
        End If
    Next span
End Function


Private Function BodyCandidateTier(ByVal cand As Dictionary, ByRef tierName As String) As Long
    Dim rid As String: rid = CStr(cand("requestId"))
    If Not m_bodyEvidenceById Is Nothing Then
        If m_bodyEvidenceById.Exists(rid) Then
            tierName = "evidence:" & CStr(m_bodyEvidenceById(rid))
            BodyCandidateTier = 0
            Exit Function
        End If
    End If
    If CBool(cand("explicit")) Then
        tierName = "pattern": BodyCandidateTier = 1
    ElseIf BodyArrivedNearWait(CDbl(cand("at"))) Then
        tierName = "wait": BodyCandidateTier = 2
    Else
        tierName = "other": BodyCandidateTier = 3
    End If
End Function


Private Function SelectBodyCandidates(ByVal candidates As Collection, ByVal isRequest As Boolean) As Collection
    Dim picked As New Collection
    Set SelectBodyCandidates = picked
    If candidates Is Nothing Then Exit Function
    Dim n As Long: n = candidates.Count
    If n = 0 Then Exit Function

    Dim items() As Dictionary, tiers() As Long, chosen() As Boolean
    ReDim items(1 To n): ReDim tiers(1 To n): ReDim chosen(1 To n)
    Dim i As Long, Item As Variant, tierName As String
    For Each Item In candidates
        i = i + 1
        Set items(i) = Item
        tiers(i) = BodyCandidateTier(items(i), tierName)
        items(i).Item("priority") = tierName
    Next Item

    Dim t As Long, taken As Long
    For t = 0 To 3
        For i = n To 1 Step -1
            If taken >= MAX_BODY_CAPTURE_COUNT Then Exit For
            If tiers(i) = t Then
                chosen(i) = True
                taken = taken + 1
            End If
        Next i
    Next t

    For i = 1 To n
        If chosen(i) Then
            picked.Add items(i)
        ElseIf isRequest Then
            BumpRequestBodySkipSummary "unselected", CStr(items(i)("method")), CStr(items(i)("key")), _
                                       CStr(items(i)("mime")), CStr(items(i)("requestId"))
        Else
            BumpBodySkipSummary "unselected", CStr(items(i)("method")), CStr(items(i)("key")), _
                                CStr(items(i)("mime")), CStr(items(i)("requestId"))
        End If
    Next i
End Function


Private Function BuildDiscoveryBodyStoreOutput() As Collection
    Dim output As New Collection
    Set BuildDiscoveryBodyStoreOutput = output

    If Not m_bodyCaptureRequested And Not m_requestBodyCaptureRequested Then Exit Function

    output.Add "=== BODY STORE (Optional Network Bodies) ==="
    output.Add "BODY-SECURITY | Request/response bodies may contain credentials, personal, authentication, or confidential data. Default BODY STORE retrieval/logging requires the recorder top-level context plus Sec-Fetch-Site same-origin/same-site/none; explicit AddBodyCapturePattern entries override that allow-list. The browser-side BiDi collector may still temporarily retain other response data until collector cleanup. Review logs before sharing with AI or public forums."
    If m_bodyCaptureRequested Then
        output.Add "BODY-CONFIG | dataType=response | mime=json-only | patterns=" & _
                   BodyCapturePatternsSummary() & " | retrievalScope=top-context+sec-fetch-site-default-or-explicit-pattern | collectorMaxEncodedDataSize=" & _
                   CStr(DEFAULT_MAX_COLLECTED_BODY_SIZE) & " | maxLoggedChars=" & _
                   CStr(DEFAULT_MAX_LOGGED_BODY_CHARS) & " | maxCount=" & _
                   CStr(MAX_BODY_CAPTURE_COUNT) & " | maxCandidates=" & CStr(MAX_BODY_CANDIDATE_INDEX) & " | selection=" & BODY_SELECTION_DESC & " | maxPerMethodKeyMime=" & CStr(MAX_BODY_PER_KEY) & _
                   " | aiCompact=True | frameJson=True | embeddedJson=True | losslessSourceMaxChars=" & CStr(BODY_AI_LOSSLESS_SOURCE_MAX_CHARS) & _
                   " | maxStringChars=" & CStr(BODY_AI_MAX_STRING_CHARS) & _
                   " | maxArrayItems=" & CStr(BODY_AI_MAX_ARRAY_ITEMS) & _
                   " | maxObjectMembers=" & CStr(BODY_AI_MAX_OBJECT_MEMBERS) & _
                   " | strictStringChars=" & CStr(BODY_AI_STRICT_MAX_STRING_CHARS) & _
                   " | strictArrayItems=" & CStr(BODY_AI_STRICT_MAX_ARRAY_ITEMS) & _
                   " | strictObjectMembers=" & CStr(BODY_AI_STRICT_MAX_OBJECT_MEMBERS)
    End If
    If m_requestBodyCaptureRequested Then
        output.Add "BODY-CONFIG | dataType=request | mime=json-only | patterns=" & _
                   BodyCapturePatternsSummary() & " | retrievalScope=top-context+sec-fetch-site-default-or-explicit-pattern | collectorMaxEncodedDataSize=" & _
                   CStr(DEFAULT_MAX_COLLECTED_BODY_SIZE) & " | maxLoggedChars=" & _
                   CStr(DEFAULT_MAX_LOGGED_BODY_CHARS) & " | maxCount=" & _
                   CStr(MAX_BODY_CAPTURE_COUNT) & " | maxCandidates=" & CStr(MAX_BODY_CANDIDATE_INDEX) & " | selection=" & BODY_SELECTION_DESC & " | maxPerMethodKeyMime=" & CStr(MAX_BODY_PER_KEY) & _
                   " | aiCompact=True | frameJson=True | embeddedJson=True | losslessSourceMaxChars=" & CStr(BODY_AI_LOSSLESS_SOURCE_MAX_CHARS) & _
                   " | maxStringChars=" & CStr(BODY_AI_MAX_STRING_CHARS) & _
                   " | maxArrayItems=" & CStr(BODY_AI_MAX_ARRAY_ITEMS) & _
                   " | maxObjectMembers=" & CStr(BODY_AI_MAX_OBJECT_MEMBERS) & _
                   " | strictStringChars=" & CStr(BODY_AI_STRICT_MAX_STRING_CHARS) & _
                   " | strictArrayItems=" & CStr(BODY_AI_STRICT_MAX_ARRAY_ITEMS) & _
                   " | strictObjectMembers=" & CStr(BODY_AI_STRICT_MAX_OBJECT_MEMBERS)
    End If

    ' Never introduce synchronous getData round-trips while a SPA wait is measuring quietness or
    ' while the async event FIFO is being dispatched. Stop normally satisfies both conditions.
    If m_waitStackDepth > 0 Or m_isProcessingQueue Then
        output.Add "[BODY-DISABLED] reason=unsafe-recovery-boundary | waitDepth=" & _
                   CStr(m_waitStackDepth) & " | processingQueue=" & LCase$(CStr(m_isProcessingQueue))
    Else
        If m_bodyCaptureRequested Then
            If Not m_bodyCaptureActive Then
                Dim Unavailable As String
                Unavailable = m_bodyCaptureUnavailableReason
                If Len(Unavailable) = 0 Then Unavailable = "collector unavailable"
                output.Add "[BODY-DISABLED] RESPONSE | reason=" & CompactBodyDiagnostic(Unavailable)
            ElseIf Not m_bodyCandidates Is Nothing Then
                Dim candidate As Variant
                For Each candidate In SelectBodyCandidates(m_bodyCandidates, False)
                    Dim bodyText As String
                    Dim missReason As String
                    Dim missDetail As String
                    Dim idText As String
                    idText = ShortId(CStr(candidate("requestId")))

                    Dim getDataOk As Boolean
                    getDataOk = TryGetCapturedResponseBody(candidate, bodyText, missReason, missDetail)

                    If getDataOk Then
                        Dim sourceChars As Long
                        sourceChars = Len(bodyText)

                        Dim wasCompacted As Boolean
                        Dim wasNormalized As Boolean
                        bodyText = CompactBodyForAiLog(bodyText, wasCompacted, wasNormalized)

                        Dim wasTruncated As Boolean
                        wasTruncated = False
                        If Len(bodyText) > DEFAULT_MAX_LOGGED_BODY_CHARS Then
                            bodyText = Left$(bodyText, DEFAULT_MAX_LOGGED_BODY_CHARS)
                            wasTruncated = True
                        End If

                        Dim sizeText As String
                        If CBool(candidate("bodySizeKnown")) Then
                            sizeText = CStr(candidate("bodySize"))
                        Else
                            sizeText = "unknown"
                        End If

                        output.Add "[BODY] RESPONSE | id=" & idText & _
                                   " | method=" & CStr(candidate("method")) & _
                                   " | status=" & CStr(candidate("status")) & _
                                   " | mime=" & CStr(candidate("mime")) & _
                                   " | key=" & CStr(candidate("key")) & _
                                   " | bodySize=" & sizeText & _
                                   " | sourceChars=" & CStr(sourceChars) & _
                                   " | loggedChars=" & CStr(Len(bodyText)) & _
                                   " | normalized=" & LCase$(CStr(wasNormalized)) & _
                                   " | compacted=" & LCase$(CStr(wasCompacted)) & _
                                   " | truncated=" & LCase$(CStr(wasTruncated)) & _
                                   " | priority=" & CStr(candidate("priority")) & " | at=" & Format$(candidate("at"), "0.00")
                        output.Add bodyText
                        output.Add "[/BODY]"
                    Else
                        Dim missLine As String
                        missLine = "[BODY-MISS] RESPONSE | reason=" & missReason & _
                                   " | id=" & idText & _
                                   " | method=" & CStr(candidate("method")) & _
                                   " | key=" & CStr(candidate("key")) & _
                                   " | priority=" & CStr(candidate("priority")) & " | at=" & Format$(candidate("at"), "0.00")
                        If Len(missDetail) > 0 Then missLine = missLine & " | detail=" & missDetail
                        output.Add missLine
                    End If
                Next candidate
            End If
        End If

        If m_requestBodyCaptureRequested Then
            If Not m_requestBodyCaptureActive Then
                Dim reqUnavailable As String
                reqUnavailable = m_requestBodyCaptureUnavailableReason
                If Len(reqUnavailable) = 0 Then reqUnavailable = "collector unavailable"
                output.Add "[BODY-DISABLED] REQUEST | reason=" & CompactBodyDiagnostic(reqUnavailable)
            ElseIf Not m_requestBodyCandidates Is Nothing Then
                Dim reqCandidate As Variant
                For Each reqCandidate In SelectBodyCandidates(m_requestBodyCandidates, True)
                    Dim reqBodyText As String
                    Dim reqMissReason As String
                    Dim reqMissDetail As String
                    Dim reqIdText As String
                    reqIdText = ShortId(CStr(reqCandidate("requestId")))

                    Dim reqGetDataOk As Boolean
                    reqGetDataOk = TryGetCapturedRequestBody(reqCandidate, reqBodyText, reqMissReason, reqMissDetail)

                    If reqGetDataOk Then
                        Dim reqSourceChars As Long
                        reqSourceChars = Len(reqBodyText)

                        Dim reqWasCompacted As Boolean
                        Dim reqWasNormalized As Boolean
                        reqBodyText = CompactBodyForAiLog(reqBodyText, reqWasCompacted, reqWasNormalized)

                        Dim reqWasTruncated As Boolean
                        reqWasTruncated = False
                        If Len(reqBodyText) > DEFAULT_MAX_LOGGED_BODY_CHARS Then
                            reqBodyText = Left$(reqBodyText, DEFAULT_MAX_LOGGED_BODY_CHARS)
                            reqWasTruncated = True
                        End If

                        Dim reqSizeText As String
                        If CBool(reqCandidate("bodySizeKnown")) Then
                            reqSizeText = CStr(reqCandidate("bodySize"))
                        Else
                            reqSizeText = "unknown"
                        End If

                        output.Add "[BODY] REQUEST | id=" & reqIdText & _
                                   " | method=" & CStr(reqCandidate("method")) & _
                                   " | mime=" & CStr(reqCandidate("mime")) & _
                                   " | key=" & CStr(reqCandidate("key")) & _
                                   " | bodySize=" & reqSizeText & _
                                   " | sourceChars=" & CStr(reqSourceChars) & _
                                   " | loggedChars=" & CStr(Len(reqBodyText)) & _
                                   " | normalized=" & LCase$(CStr(reqWasNormalized)) & _
                                   " | compacted=" & LCase$(CStr(reqWasCompacted)) & _
                                   " | truncated=" & LCase$(CStr(reqWasTruncated)) & _
                                   " | priority=" & CStr(reqCandidate("priority")) & " | at=" & Format$(reqCandidate("at"), "0.00")
                        output.Add reqBodyText
                        output.Add "[/BODY]"
                    Else
                        Dim reqMissLine As String
                        reqMissLine = "[BODY-MISS] REQUEST | id=" & reqIdText & _
                                      " | reason=" & reqMissReason & _
                                      " | method=" & CStr(reqCandidate("method")) & _
                                      " | mime=" & CStr(reqCandidate("mime")) & _
                                      " | key=" & CStr(reqCandidate("key")) & _
                                      " | priority=" & CStr(reqCandidate("priority")) & " | at=" & Format$(reqCandidate("at"), "0.00")
                        If Len(reqMissDetail) > 0 Then reqMissLine = reqMissLine & " | detail=" & reqMissDetail
                        output.Add reqMissLine
                    End If
                Next reqCandidate
            End If
        End If
    End If

    If Not m_bodySkipSummary Is Nothing Then
        Dim summaryKey As Variant
        Dim summary As Dictionary
        For Each summaryKey In m_bodySkipSummary.keys
            Set summary = m_bodySkipSummary(summaryKey)
            output.Add "[BODY-SKIP] reason=" & CStr(summary("reason")) & _
                       " | count=" & CStr(summary("count")) & _
                       " | firstId=" & ShortId(CStr(summary("firstId"))) & _
                       " | method=" & CStr(summary("method")) & _
                       " | mime=" & CStr(summary("mime")) & _
                       " | key=" & CStr(summary("key"))
        Next summaryKey
    End If

    If Not m_requestBodySkipSummary Is Nothing Then
        Dim reqSummaryKey As Variant
        For Each reqSummaryKey In m_requestBodySkipSummary.keys
            Dim reqSummary As Dictionary
            Set reqSummary = m_requestBodySkipSummary(CStr(reqSummaryKey))
            output.Add "[BODY-SKIP] REQUEST | reason=" & CStr(reqSummary("reason")) & _
                       " | count=" & CStr(reqSummary("count")) & _
                       " | firstId=" & ShortId(CStr(reqSummary("firstId"))) & _
                       " | method=" & CStr(reqSummary("method")) & _
                       " | mime=" & CStr(reqSummary("mime")) & _
                       " | key=" & CStr(reqSummary("key"))
        Next reqSummaryKey
    End If

    AppendBodyStoreStats output

End Function

Public Sub StartDiscoveryLog(Optional ByVal excludeImagesAndCss As Boolean = True, _
                             Optional ByVal captureDomActivity As Boolean = True, _
                             Optional ByVal captureResponseBodies As Boolean = True, _
                             Optional ByVal captureRequestBodies As Boolean = False, _
                             Optional ByVal excludeScripts As Boolean = True, _
                             Optional ByVal captureUserActions As Boolean = False, _
                             Optional ByVal capturePopupActions As Boolean = True, _
                             Optional ByVal captureFrameDomActivity As Boolean = True)
    ' Stage all recorder-owned objects and scalars locally. No live recorder state is changed
    ' until session.subscribe succeeds, so a failed start leaves an existing recorder intact
    ' and never creates a half-enabled new recorder.
    Dim stagedLogs As New Collection
    Dim stagedSuppByKey As New Dictionary
    Dim stagedRequestUrlById As New Dictionary
    Dim stagedRequestKeyById As New Dictionary
    Dim stagedStartTime As Double
    Dim stagedBodyCollectorId As String
    Dim stagedBodyContextId As String
    Dim stagedBodyCaptureActive As Boolean
    Dim stagedBodyUnavailableReason As String
    Dim stagedBodyCandidates As New Collection
    Dim stagedBodyCandidateCountByKey As New Dictionary
    Dim stagedBodySkipSummary As New Dictionary
    Dim stagedRequestBodyCollectorId As String
    Dim stagedRequestBodyContextId As String
    Dim stagedRequestBodyCaptureActive As Boolean
    Dim stagedRequestBodyUnavailableReason As String
    Dim stagedRequestBodyCandidates As New Collection
    Dim stagedRequestBodyCandidateCountByKey As New Dictionary
    Dim stagedRequestBodySkipSummary As New Dictionary
    Dim events(3) As String

    ' A stale controller must be closed before a new recording. Check before staging/commit.
    If Len(m_discoveryStopTabContextId) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:StartDiscoveryLog", _
                  "A previous control tab is still registered. Call CloseDiscoveryStopTab first."
    End If

    ' Fail closed when a prior preload could not be removed; never silently ignore actions.
    If Len(m_userActionPreloadScriptId) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:StartDiscoveryLog", _
                  "Previous user-action preload cleanup is still pending. Close the browser " & _
                  "session; start a fresh WebDriver session with a new BiDiCommandWrapper, " & _
                  "then retry. Do not reuse this wrapper while cleanup remains pending."
    End If

    ' capturePopupActions (default True) only takes effect with captureUserActions:=True;
    ' pass capturePopupActions:=False to keep the observer on the recorder top tree only.

    m_discoveryStartInProgress = True
    On Error GoTo StartFailed

    ' Recorder timestamps are seconds; NowMs values are divided by 1000 consistently.
    stagedStartTime = socket_.nowMs() / 1000

    events(0) = "network.fetchError"
    events(1) = "browsingContext.load"
    events(2) = "browsingContext.domContentLoaded"
    events(3) = "network.beforeRequestSent"

    ' Keep responseCompleted globally available for continuous [RES]/BODY observation.
    ' Reuse an existing GLOBAL subscription when present; otherwise create one. No recorder-specific
    ' ownership ID is tracked because cleanup is handled by the wrapper-wide subscription registry.
    Me.ExecuteSessionSubscribe events

    If m_activeSubscriptions Is Nothing Then Set m_activeSubscriptions = New Dictionary

    If Not m_activeSubscriptions.Exists("network.responseCompleted") Then
        Call Me.ExecuteSessionSubscribe(Array("network.responseCompleted"), Silent:=True)
    End If

    ' Recorder coverage requires the exact GLOBAL subscription key. A context-scoped
    ' network.responseCompleted|<ctx> entry is intentionally not sufficient.
    If Not m_activeSubscriptions.Exists("network.responseCompleted") Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:StartDiscoveryLog", _
                  "Unable to establish the global network.responseCompleted subscription required by Discovery Log."
    End If

    ' Download events are optional: failure cannot disable the ordinary recorder.
    ' Existing wrapper-wide subscriptions are reused by ExecuteSessionSubscribe.
    Dim stagedDownloadEventsAvailable As Boolean
    Dim downloadSubscribeResult As String
    On Error Resume Next
    downloadSubscribeResult = Me.ExecuteSessionSubscribe(Array( _
        "browsingContext.downloadWillBegin", "browsingContext.downloadEnd"), , True)
    Err.Clear
    On Error GoTo StartFailed
    stagedDownloadEventsAvailable = _
        m_activeSubscriptions.Exists("browsingContext.downloadWillBegin") And _
        m_activeSubscriptions.Exists("browsingContext.downloadEnd")

    ' JS dialog events are optional in the same way.
    Dim stagedPromptEventsAvailable As Boolean
    On Error Resume Next
    Call Me.ExecuteSessionSubscribe(Array( _
        "browsingContext.userPromptOpened", "browsingContext.userPromptClosed"), , True)
    Err.Clear
    On Error GoTo StartFailed
    stagedPromptEventsAvailable = _
        m_activeSubscriptions.Exists("browsingContext.userPromptOpened") And _
        m_activeSubscriptions.Exists("browsingContext.userPromptClosed")

    ' Body capture is opt-in and capability-probed by attempting the collector once. Failure does
    ' not disable the ordinary Discovery recorder. A previous unconfirmed collector cleanup blocks
    ' creation of another collector so we never accumulate browser-side collectors blindly.
    If m_bodyCollectorCleanupRequired Or Len(m_bodyCollectorId) > 0 Then
        Dim priorCleanupFailure As String
        If Not ReleaseBodyDataCollectorBestEffort(priorCleanupFailure) Then
            If captureResponseBodies Then _
                stagedBodyUnavailableReason = "previous collector cleanup pending: " & priorCleanupFailure
        End If
    End If

    If m_requestBodyCollectorCleanupRequired Or Len(m_requestBodyCollectorId) > 0 Then
        Dim priorRequestCleanupFailure As String
        If Not ReleaseRequestBodyDataCollectorBestEffort(priorRequestCleanupFailure) Then
            If captureRequestBodies Then _
                stagedRequestBodyUnavailableReason = "previous request collector cleanup pending: " & priorRequestCleanupFailure
        End If
    End If

    If captureResponseBodies Then
        If Len(stagedBodyUnavailableReason) = 0 Then
            Dim bodyCtxErr As Long
            Dim bodyCtxErrDesc As String
            On Error Resume Next
            stagedBodyContextId = GetMainContextId()
            bodyCtxErr = Err.Number
            bodyCtxErrDesc = Err.description
            Err.Clear
            On Error GoTo StartFailed

            If bodyCtxErr <> 0 Or Len(stagedBodyContextId) = 0 Then
                stagedBodyUnavailableReason = "unable to resolve top-level context: " & CompactBodyDiagnostic(bodyCtxErrDesc)
            ElseIf TryCreateNetworkDataCollector("response", stagedBodyContextId, stagedBodyCollectorId, stagedBodyUnavailableReason) Then
                stagedBodyCaptureActive = True
            End If
        End If
    End If

    If captureRequestBodies Then
        If Len(stagedRequestBodyUnavailableReason) = 0 Then
            Dim reqBodyCtxErr As Long
            Dim reqBodyCtxErrDesc As String
            On Error Resume Next
            stagedRequestBodyContextId = GetMainContextId()
            reqBodyCtxErr = Err.Number
            reqBodyCtxErrDesc = Err.description
            Err.Clear
            On Error GoTo StartFailed

            If reqBodyCtxErr <> 0 Or Len(stagedRequestBodyContextId) = 0 Then
                stagedRequestBodyUnavailableReason = "unable to resolve top-level context: " & CompactBodyDiagnostic(reqBodyCtxErrDesc)
            ElseIf TryCreateNetworkDataCollector("request", stagedRequestBodyContextId, stagedRequestBodyCollectorId, stagedRequestBodyUnavailableReason) Then
                stagedRequestBodyCaptureActive = True
            End If
        End If
    End If

    ' ctx= marking on network lines is relative to this context; resolution is best-effort.
    Dim stagedRecorderCtx As String
    stagedRecorderCtx = stagedBodyContextId
    If Len(stagedRecorderCtx) = 0 Then stagedRecorderCtx = stagedRequestBodyContextId
    If Len(stagedRecorderCtx) = 0 Then
        On Error Resume Next
        stagedRecorderCtx = GetMainContextId()
        If Err.Number <> 0 Then stagedRecorderCtx = vbNullString
        Err.Clear
        On Error GoTo StartFailed
    End If

    ' Commit the staged recorder as one logical transaction. Publish m_isRecording last so
    ' guarded append paths never observe an enabled recorder with uninitialized collections.
    m_isRecording = False
    Set m_recorderLogs = stagedLogs
    Set m_recSuppByKey = stagedSuppByKey
    Set m_reportedInvalidSelectors = New Dictionary
    Set m_recRequestUrlById = stagedRequestUrlById
    Set m_recRequestKeyById = stagedRequestKeyById
    m_recorderStartTime = stagedStartTime
    m_excludeResources = excludeImagesAndCss
    m_excludeScripts = excludeScripts
    ResetRecorderQueueStats
    m_recSuppOverflowCount = 0
    m_droppedHeadCount = 0
    ResetRecorderRequestHopRunState
    m_recorderTopContextId = stagedRecorderCtx
    m_recDownloadEventsAvailable = stagedDownloadEventsAvailable
    m_recPromptEventsAvailable = stagedPromptEventsAvailable
    m_recPromptLineCount = 0
    m_bodyCaptureRequested = captureResponseBodies
    m_bodyCaptureActive = stagedBodyCaptureActive
    m_bodyCaptureUnavailableReason = stagedBodyUnavailableReason
    m_bodyCollectorId = stagedBodyCollectorId
    m_bodyCollectorContextId = stagedBodyContextId
    m_bodyCollectorCleanupRequired = (Len(stagedBodyCollectorId) > 0)
    Set m_bodyCandidates = stagedBodyCandidates
    Set m_bodyCandidateCountByKey = stagedBodyCandidateCountByKey
    Set m_bodySkipSummary = stagedBodySkipSummary
    m_bodyCandidateSeq = 0
    Set m_bodyEvidenceById = Nothing
    Set m_bodyWaitSpans = Nothing
    m_requestBodyCaptureRequested = captureRequestBodies
    m_requestBodyCaptureActive = stagedRequestBodyCaptureActive
    m_requestBodyCaptureUnavailableReason = stagedRequestBodyUnavailableReason
    m_requestBodyCollectorId = stagedRequestBodyCollectorId
    m_requestBodyCollectorContextId = stagedRequestBodyContextId
    m_requestBodyCollectorCleanupRequired = (Len(stagedRequestBodyCollectorId) > 0)
    Set m_requestBodyCandidates = stagedRequestBodyCandidates
    Set m_requestBodyCandidateCountByKey = stagedRequestBodyCandidateCountByKey
    Set m_requestBodySkipSummary = stagedRequestBodySkipSummary
    m_discoveryDomCaptureEnabled = captureDomActivity
    m_discoveryManualPumpActive = False
    m_discoveryDomContextId = vbNullString
    m_nextDiscoveryDomPollMs = 0#
    ClearDiscoveryNavPause
    ClearDiscoveryPromptPause
    m_discoveryNavPauseDocUrl = vbNullString
    m_discoveryStopRequested = False
    m_discoveryStopTabDestroyed = False
    m_discoveryStopTabUsed = False
    m_discoveryStopTabToken = vbNullString
    m_captureUserActions = captureUserActions
    m_actionSessionToken = Format$(stagedStartTime * 1000#, "0")
    m_userActionCount = 0
    m_userActionConfirmCount = 0
    m_userActionInstallCount = 0
    m_userActionTopReadyCount = 0
    m_userActionMissingRealm = 0
    m_userActionParseErrors = 0
    m_userActionCleanupWarnings = 0
    m_userActionRebindCount = 0
    m_userActionRebindErrors = 0
    m_userActionRebindGone = 0
    Set m_userActionReadyRealmByContext = New Dictionary
    Set m_userActionSeenPushKeys = New Dictionary
    ResetUserActionSeqState True
    Set m_userActionCtxUrlByRealm = New Dictionary
    m_userActionReplayDropped = 0
    Set m_userActionLastDclRealmByContext = New Dictionary
    Set m_userActionContextUrlByContext = New Dictionary
    Set m_userActionPendingRebind = New Dictionary
    ResetPopupActionScopeState
    m_capturePopupActions = captureUserActions And capturePopupActions
    ' Frame DOM activity rides on the user-action preload, so it needs captureUserActions:=True.
    m_captureFrameDom = captureUserActions And captureFrameDomActivity
    m_frameDomPushCount = 0
    m_frameDomUnscopedDropped = 0
    If m_capturePopupActions Then
        Set m_popupScopeAllowed = New Dictionary
        Set m_popupScopeRejected = New Dictionary
        Set m_userActionSeenContexts = New Dictionary
        Set m_popupPending = New Collection
        Set m_popupOpenedContexts = New Dictionary
        Set m_popupEnsureDue = New Dictionary
        If Len(m_recorderTopContextId) > 0 Then m_popupScopeAllowed(m_recorderTopContextId) = True
    End If

    ' A reused wrapper starts recording with all carryover diagnostics cleared.
    Set m_waitJsonRecords = Nothing
    m_hasCarryoverHintForNextWait = False
    m_carryoverContextId = vbNullString
    m_carryoverNoteArmedThisWait = False
    m_carryoverNoteEmittedThisWait = False

    m_isRecording = True
    m_discoveryStartInProgress = False
    RaiseRecorderFifoCap

    ' Manual actions are opt-in. Install once before the caller navigates; preload
    ' covers the top context and every new descendant without polling by URL.
    If m_captureUserActions Then
        Dim actionStartError As String
        On Error Resume Next
        StartDiscoveryUserActionPreload
        If Err.Number <> 0 Then actionStartError = Err.description
        Err.Clear
        On Error GoTo StartFailed
        If Len(actionStartError) > 0 Then
            PushTimelineLine "[USER-ACTION-ROUTE-SILENT] reason=preload-install-failed | detail=" & _
                             CompactBodyDiagnostic(actionStartError)
        End If
    End If

    ' Prime manual DOM capture before control returns to the caller. Querying first drains any
    ' stale pre-recording changeList entries; if no healthy probe exists, the same call injects
    ' one. This is best-effort: network/lifecycle recording remains useful even if a page realm
    ' temporarily refuses the probe.
    If m_discoveryDomCaptureEnabled Then
        Dim probeReady As Boolean
        probeReady = CaptureDiscoverySpaActivity(m_discoveryDomContextId, discardChanges:=True)
        ScheduleNextDiscoveryDomPoll probeReady
    End If

    Debug.Print "BiDi Recorder: Started. (Filter Resources: " & excludeImagesAndCss & _
                ", Filter Scripts: " & excludeScripts & _
                ", DOM Activity: " & captureDomActivity & _
                ", User Actions: " & captureUserActions & _
                ", Frame DOM: " & m_captureFrameDom & _
                ", Response Bodies: " & IIf(m_bodyCaptureActive, "On", IIf(captureResponseBodies, "Unavailable", "Off")) & _
                ", Request Bodies: " & IIf(m_requestBodyCaptureActive, "On", IIf(captureRequestBodies, "Unavailable", "Off")) & ")"
    Exit Sub

StartFailed:
    m_discoveryStartInProgress = False
    Dim errNum As Long: errNum = Err.Number
    Dim errSrc As String: errSrc = Err.source
    Dim errDesc As String: errDesc = Err.description

    Resume DiscoveryStartFailureCleanup

DiscoveryStartFailureCleanup:
    ' If staging created a remote collector but a later start step failed, remove it before
    ' surfacing the original recorder-start error. Cleanup failure is diagnostic only here.
    If Len(stagedBodyCollectorId) > 0 Then
        Dim stagedCleanupFailure As String
        On Error Resume Next
        Call TryRemoveDataCollectorById(stagedBodyCollectorId, stagedCleanupFailure)
        On Error GoTo 0
    End If
    If Len(stagedRequestBodyCollectorId) > 0 Then
        Dim stagedRequestCleanupFailure As String
        On Error Resume Next
        Call TryRemoveDataCollectorById(stagedRequestBodyCollectorId, stagedRequestCleanupFailure)
        On Error GoTo 0
    End If

    Err.Raise errNum, errSrc, errDesc
End Sub

Public Sub StopAndSaveDiscoveryLog(Optional ByVal filePath As String = ".\discovery_log.txt")
    ' Keep stream references visible to the failure-cleanup path.
    Dim stm As ADODB.Stream
    Dim outStm As ADODB.Stream

    Dim stopErrNumber As Long
    Dim stopErrSource As String
    Dim stopErrDescription As String

    On Error GoTo StopFailed

    ' Drain the queue before setting m_isRecording=False because event dispatch records only
    ' while that flag is True. RecordEventsForSeconds owns the final manual DOM sample; Stop does
    ' not consume the SPA probe outside that explicit manual recording window.
    Call ProcessRecorderQueue
    If m_capturePopupActions Then ResolvePendingPopupPushesSafe True

    ' Stop future injections and detach live JS listeners once (not every 300 ms).
    ' Any network/log events generated during cleanup are drained before summary.
    If m_captureUserActions And Len(m_userActionPreloadScriptId) > 0 Then
        Dim actionStopError As String
        On Error Resume Next
        StopDiscoveryUserActionPreload
        If Err.Number <> 0 Then actionStopError = Err.description
        Err.Clear
        On Error GoTo StopFailed
        If Len(actionStopError) > 0 Then
            m_userActionCleanupWarnings = m_userActionCleanupWarnings + 1
            PushTimelineLine "[USER-ACTION-CLEANUP-WARN] " & CompactBodyDiagnostic(actionStopError)
        End If
    End If
    ProcessRecorderQueue
    If m_capturePopupActions Then ResolvePendingPopupPushesSafe True

    ' Record the request-hop summary while the recorder timeline is still writable.
    AppendRecorderUnpairedRequestSummary
    AppendRecorderQueueStats
    AppendUserActionStats

    m_isRecording = False
    RestoreRecorderFifoCap True

    Dim bodyCaptureWasActive As Boolean
    bodyCaptureWasActive = m_bodyCaptureActive
    Dim requestBodyCaptureWasActive As Boolean
    requestBodyCaptureWasActive = m_requestBodyCaptureActive

    Dim bodyStoreOutput As Collection
    Set bodyStoreOutput = BuildDiscoveryBodyStoreOutput()

    Dim bodyCleanupFailure As String
    If Not ReleaseBodyDataCollectorBestEffort(bodyCleanupFailure) Then
        If Not bodyStoreOutput Is Nothing Then
            If m_bodyCaptureRequested Then _
                bodyStoreOutput.Add "[BODY-CLEANUP-WARN] collector cleanup unconfirmed | detail=" & _
                                    CompactBodyDiagnostic(bodyCleanupFailure)
        End If
    End If
    Dim requestBodyCleanupFailure As String
    If Not ReleaseRequestBodyDataCollectorBestEffort(requestBodyCleanupFailure) Then
        If Not bodyStoreOutput Is Nothing Then
            If m_requestBodyCaptureRequested Then _
                bodyStoreOutput.Add "[BODY-CLEANUP-WARN] REQUEST collector cleanup unconfirmed | detail=" & _
                                    CompactBodyDiagnostic(requestBodyCleanupFailure)
        End If
    End If

    If (m_bodyCaptureRequested Or m_requestBodyCaptureRequested) And Not bodyStoreOutput Is Nothing Then _
        bodyStoreOutput.Add "=== END BODY STORE ==="

    If m_recorderLogs Is Nothing Then
        m_discoveryDomCaptureEnabled = False
        m_discoveryManualPumpActive = False
        m_discoveryDomContextId = vbNullString
        m_nextDiscoveryDomPollMs = 0#
        ClearDiscoveryNavPause
        ClearDiscoveryPromptPause
        m_captureUserActions = False
        m_captureFrameDom = False
        ResetPopupActionScopeState
        m_actionSessionToken = vbNullString
        ResetDiscoveryBodyRunState
        ResetRecorderRequestHopRunState
        Exit Sub
    End If

    AppendSuppressedSummary

    ' Save when either the timeline has entries OR BODY STORE has diagnostic output.
    ' This matters for guard tests where an oversized request can be classified before
    ' any ordinary timeline line survives into the recorder collection.
    Dim shouldWriteDiscoveryOutput As Boolean
    shouldWriteDiscoveryOutput = (m_recorderLogs.Count > 0)
    If Not shouldWriteDiscoveryOutput Then
        If Not bodyStoreOutput Is Nothing Then
            shouldWriteDiscoveryOutput = (bodyStoreOutput.Count > 0)
        End If
    End If

    If shouldWriteDiscoveryOutput Then

        ' Resolve relative paths against the folder of the document that owns the active VBA project.
        filePath = WebShared.getFullLocalPath(filePath, targetExists:=False)

        ' ADODB.Stream is used to write UTF-8 without a BOM.
        Set stm = New ADODB.Stream
        stm.Type = 2                      ' adTypeText
        stm.Charset = "utf-8"
        stm.Open

        stm.writeText "=== BiDi Discovery Log (Optimized for AI Analysis) ===" & vbCrLf
        stm.writeText "Timestamp | Type | Method/Status | MIME | URL/Detail" & vbCrLf
        stm.writeText "CONFIG | minStableMs(default)=" & DEFAULT_IDLE_STABLE_MS & _
                      " | maxTimeoutMs(default)=" & DEFAULT_IDLE_TIMEOUT_MS & _
                      " | excludeResources=" & m_excludeResources & _
                      " | manualDomCapture=" & m_discoveryDomCaptureEnabled & _
                      " | manualUserActions=" & m_captureUserActions & _
                      " | userActionScript=" & USER_ACTION_SCRIPT_VERSION & _
                      IIf(m_captureFrameDom, " | frameDomActivity=True", "") & _
                      IIf(m_capturePopupActions, " | popupActions=True", "") & _
                      " | downloadEvents=" & DiscoveryDownloadEventsStatus() & _
                      " | promptEvents=" & IIf(m_recPromptEventsAvailable, "on", "unavailable") & _
                      " | recorderCtx=" & IIf(Len(m_recorderTopContextId) > 0, m_recorderTopContextId, "unresolved") & vbCrLf
        If m_bodyCaptureRequested Then
            stm.writeText "BODY-CONFIG | requested=True | active=" & bodyCaptureWasActive & _
                          " | dataType=response | mime=json-only | patterns=" & BodyCapturePatternsSummary() & _
                          " | retrievalScope=top-context+sec-fetch-site-default-or-explicit-pattern" & _
                          " | collectorMaxEncodedDataSize=" & DEFAULT_MAX_COLLECTED_BODY_SIZE & _
                          " | maxLoggedChars=" & DEFAULT_MAX_LOGGED_BODY_CHARS & _
                          " | maxCount=" & MAX_BODY_CAPTURE_COUNT & _
                          " | maxCandidates=" & MAX_BODY_CANDIDATE_INDEX & " | selection=" & BODY_SELECTION_DESC & _
                          " | maxPerMethodKeyMime=" & MAX_BODY_PER_KEY & _
                          " | aiCompact=True | frameJson=True | embeddedJson=True | losslessSourceMaxChars=" & BODY_AI_LOSSLESS_SOURCE_MAX_CHARS & _
                          " | maxStringChars=" & BODY_AI_MAX_STRING_CHARS & _
                          " | maxArrayItems=" & BODY_AI_MAX_ARRAY_ITEMS & _
                          " | maxObjectMembers=" & BODY_AI_MAX_OBJECT_MEMBERS & _
                          " | strictStringChars=" & BODY_AI_STRICT_MAX_STRING_CHARS & _
                          " | strictArrayItems=" & BODY_AI_STRICT_MAX_ARRAY_ITEMS & _
                          " | strictObjectMembers=" & BODY_AI_STRICT_MAX_OBJECT_MEMBERS & vbCrLf
        End If
        If m_requestBodyCaptureRequested Then
            stm.writeText "BODY-CONFIG | requested=True | active=" & requestBodyCaptureWasActive & _
                          " | dataType=request | mime=json-only | patterns=" & BodyCapturePatternsSummary() & _
                          " | retrievalScope=top-context+sec-fetch-site-default-or-explicit-pattern" & _
                          " | collectorMaxEncodedDataSize=" & DEFAULT_MAX_COLLECTED_BODY_SIZE & _
                          " | maxLoggedChars=" & DEFAULT_MAX_LOGGED_BODY_CHARS & _
                          " | maxCount=" & MAX_BODY_CAPTURE_COUNT & _
                          " | maxCandidates=" & MAX_BODY_CANDIDATE_INDEX & " | selection=" & BODY_SELECTION_DESC & _
                          " | maxPerMethodKeyMime=" & MAX_BODY_PER_KEY & _
                          " | aiCompact=True | frameJson=True | embeddedJson=True | losslessSourceMaxChars=" & BODY_AI_LOSSLESS_SOURCE_MAX_CHARS & _
                          " | maxStringChars=" & BODY_AI_MAX_STRING_CHARS & _
                          " | maxArrayItems=" & BODY_AI_MAX_ARRAY_ITEMS & _
                          " | maxObjectMembers=" & BODY_AI_MAX_OBJECT_MEMBERS & _
                          " | strictStringChars=" & BODY_AI_STRICT_MAX_STRING_CHARS & _
                          " | strictArrayItems=" & BODY_AI_STRICT_MAX_ARRAY_ITEMS & _
                          " | strictObjectMembers=" & BODY_AI_STRICT_MAX_OBJECT_MEMBERS & vbCrLf
        End If
        ' Ring-buffer head eviction is reported so a truncated timeline is never mistaken for
        ' a complete capture.
        If m_droppedHeadCount > 0 Then
            stm.writeText "TRUNCATED | dropped " & m_droppedHeadCount & _
                          " oldest timeline line(s); only the most recent " & MAX_LOG_SIZE & _
                          " event(s) are shown. Earlier events existed but were evicted (ring buffer)." & vbCrLf
        End If
        stm.writeText "LEGEND | [RES] carries: id=<reqId; a redirect chain reuses the SAME id, pairing its hops> key=<normalized network endpoint; URL fragment removed ([NAV] shows #<fragment-redacted>); query parameter names preserved with values stripped, except the rpcids value and token-shaped action values (operation names such as UpdateItem) retained> idle=<skip|track: was this URL in the idle probes ignore set>" & vbCrLf
        stm.writeText "LEGEND | [REQ]=request start (network.beforeRequestSent; recording-only, not wired to consensus). During Discovery recording, GLOBAL network.responseCompleted remains subscribed through navigation URL-stability so [RES] and BODY candidate coverage are continuous. Per-request latency (dur=) is not computed." & vbCrLf
        stm.writeText "LEGEND | downloadEvents=on means both BiDi download events were subscribed; unavailable means the recorder cannot determine whether downloads occurred. [DOWNLOAD-WILL-BEGIN] and [DOWNLOAD-END] correlate by download/navigation IDs (download may be (missing); then match by context+navigation); [DOWNLOAD-END] status=complete is browser-reported, not a disk verification. URL keys are normalized; filepath is a basename only. Filenames and paths can still disclose sensitive details; review before sharing." & vbCrLf
        stm.writeText "LEGEND | A [RES] 200 followed by [ERR] net::ERR_ABORTED for a file may reflect handoff to native download handling; this pair ALONE proves neither successful nor failed download. Check [DOWNLOAD-END] when downloadEvents=on." & vbCrLf
        stm.writeText "LEGEND | [NAV-TARGET] = the URL passed to ExecuteNavigateAndGetStatus while recording, logged as given (query and fragment included). Review before sharing." & vbCrLf
        If m_recPromptLineCount > 0 Then
            stm.writeText "LEGEND | [USER-PROMPT-OPENED]/[USER-PROMPT-CLOSED] = a JavaScript alert/confirm/prompt/beforeunload dialog. handler= is the session's unhandledPromptBehavior for that dialog: ignore = the dialog stayed open until a person (or an armed answer) closed it, and accepted= on CLOSED is that choice; accept/dismiss = the browser closed it at once, so accepted= reflects the session setting, not a human choice. messageLen/defaultValueLen/userTextLen are character counts only: dialog text and typed prompt text are never logged. ctx= follows the network-line rule." & vbCrLf
            stm.writeText "LEGEND | Manual [SPA-ACT] DOM sampling pauses while any dialog is open; promptPollPauses (in [RECORDER-QUEUE-STATS], shown when nonzero) counts those pauses. [USER-PROMPT-ARM]/[USER-PROMPT-DISARM] appear when automation armed an answer with ArmUserPromptAnswer; DISARM unused=true means no dialog consumed it; otherContextPrompts= counts dialogs it skipped because they opened in another tab." & vbCrLf
        End If
        If m_captureUserActions Then
            stm.writeText "LEGEND | [USER-ACTION] records opt-in manual pointerdown/click/focusin/change event snapshots with target/actionable/ancestor/child/shadowHost clues. These are not verified XPaths; closed Shadow Roots may be opaque and ctx may change after navigation. " & vbCrLf
            stm.writeText "LEGEND | Typed input contents are NEVER collected by this observer: valueLen= carries character counts only. For INPUT types button/submit/reset/image, the displayed value attribute may be recorded (max 96 chars); other INPUT values are shown as (len=N). On select change, selectedText= can include page-defined option labels, which may contain personal information. Unknown attribute values are omitted; only data-testid, data-test, data-qa, data-cy, and date-shaped data-iso expose data-* values (capped); other data-* attributes retain names only. class= keeps up to 96 chars of whole class names (a trailing ... means more names follow) on target, actionable, dialog, shadowHost and ancestors; a bare class means the value was left out (child elements, or no room in the line). URL attributes/frameUrl are resolved against the page base URL (where applicable), sanitized to origin+pathname, and capped; query and fragment are omitted. These are NOT literal DOM attributes. " & vbCrLf
            stm.writeText "LEGEND | SELECT: selectedText on event=pointerdown is the choice BEFORE the list opens; on event=change or event=click it is the choice after picking. Re-picking the current value fires no change event, so an event=click line with selectedText and no change means the value stayed as shown (re-picked, or the list was closed without a new choice)." & vbCrLf
            stm.writeText "LEGEND | When document.open/write replaces a document (for example an iframe filled by its parent page), the observer restores its own listeners inside the page. rehooks= in [USER-ACTION-STATS] counts only the rehooks requested by the wrapper, not these." & vbCrLf
            stm.writeText "LEGEND | frameUrl is read from page document location and may switch to a writer URL after document.open(). ctxUrl is the first observed NAV/DCL URL for the active READY realm, retained through same-realm rewrites (not a fresh getTree URL). READY uses ctxUrl=(pending) until its realm's first observed DCL. Resolve frames by ctx and verify live browsingContext.getTree before replay; never use frameUrl alone. Child option[selected] is an HTML default attribute; current SELECT choice comes from selectedText/selectedCount. " & vbCrLf
            stm.writeText "LEGEND | Permitted locator attribute values and visible labels/text may still reveal personal information, and paths may carry identifiers. Review the entire log before sharing. [NAV-TARGET] is a separate existing field that may retain query/fragment values. " & vbCrLf
            stm.writeText "LEGEND | [USER-ACTION-CONFIRM] pairs click to pointerdown within 1500ms by realm/seq; no confirm is not proof of failure. A click immediately after select change on the same element is suppressed as a duplicate, as are the click and focusin that a clicked <label> forwards to its control (the label click is the action; the control's change still follows). [USER-ACTION-STATS] records count, installs, missing realms, parse errors, listener rehooks/errors, and cleanup warnings. A rehook is requested only after repeated domContentLoaded with no new READY realm; it is not proof of document.open. " & vbCrLf
            stm.writeText "LEGEND | A pointerdown with no [USER-ACTION-CONFIRM] can be a drag: HTML5 drag-and-drop, a slider, a scrollbar, or a text selection. Drops, scrolling, hover, and individual key presses (Enter, Tab, Esc, arrows) are not recorded, and neither are edits inside contenteditable editors (for example rich-text editors in an iframe). Do not replay such a pointerdown as a click without checking the live page." & vbCrLf
            stm.writeText "LEGEND | replayDropped (in [USER-ACTION-STATS]) counts action pushes the browser delivered again for the same realm and seq; each is logged only once. On Edge this happened when Back restored a page from the back/forward cache: no [NAV] appears, and [USER-ACTION-RESTORED] marks the page shown again. Replay that step with history navigation (ExecuteTraverseHistory), not a fresh navigate." & vbCrLf
            stm.writeText "LEGEND | Sequence checks: each realm's observer numbers its pointerdown/click/focusin/change pushes 1,2,3... (click-confirm reuses the pointerdown seq). [USER-ACTION-GAP] lists numbers below the highest logged seq that never arrived; reason=scope-dropped means the recorder itself discarded them while deciding popup scope (pendingOverflow/unresolvedDropped), reason=unaccounted means no recorder-side reason is known." & vbCrLf
            stm.writeText "LEGEND | Sequence checks (end): At Stop each live in-scope realm reports its last issued seq; [USER-ACTION-SEQ-END] status=gap lists numbers after the highest logged seq that never arrived. seqEndChecked counts realms verified this way; seqEndUnverified counts realms that could not be read (navigated away, closed, or dispose failed): their tail loss is unknown, not zero. [USER-ACTION-CONFIRM-ORPHAN] is a click confirm whose pointerdown never arrived. A gap shows that an action push was lost; it does not show the cause (compare asyncLossSinceStart fifoOverflow, but do not attribute an individual gap to it)." & vbCrLf
            stm.writeText "LEGEND | event=focusin means an element gained focus, not necessarily an explicit user action. It may occur when focus returns to the opener after a popup closes, when a JS dialog closes, or after a keyboard Tab move. It also fires on the element that last had focus whenever the browser window or tab regains focus, including after Back shows a cached page ([USER-ACTION-RESTORED]); such a focusin is not a user action. Do not replay focusin alone as a click or keystroke; interpret it using surrounding actions and context transitions." & vbCrLf
            stm.writeText "LEGEND | actionable=(none) means no button, link, form control, label with a control, or ARIA widget role was on the event path (page background, a text-selection drag, or a custom clickable element without a role). Such lines carry no text=/children=; targetText= appears only when the target is not html/body, has at most 3 child elements, and its whole visible text is 60 chars or less (a short label, never a container dump). Do NOT turn an actionable=(none) line into a replay step without confirming it against the live DOM." & vbCrLf
            stm.writeText "LEGEND | sibling=k/n gives the position of the actionable element (or the target when actionable=(none)) among its parent's child elements with the same tag, as in XPath parent/button[k]. It appears only for elements without an id that have same-tag siblings, and it is the position at event time, not a stable locator; prefer text or attributes when they are distinctive. In text=/targetText=, \u00a0 marks a non-breaking space (U+00A0) that the page text really contains. XPath normalize-space() does not treat it as a space: build such text in VBA with ChrW(160), or match the words around it with contains()." & vbCrLf
            If m_capturePopupActions Then
                stm.writeText "LEGEND | popupActions=True: the action observer is registered for ALL browsing contexts, but a [USER-ACTION] is logged only from the recorder top context, its descendant frames, and top-level contexts whose BiDi originalOpener (or parent frame) is already in scope. [USER-ACTION-SCOPE] status=added marks such a popup/tab with its opener ctx and first URL; use it to switch browsing context during replay (the popup is a separate top-level context, not a frame). Pushes from unrelated tabs and the STOP tab are discarded without logging their content; counts appear in [USER-ACTION-SCOPE-STATS]." & vbCrLf
                stm.writeText "LEGEND | [USER-ACTION-SCOPE] status=ensured means the observer was re-attached or installed shortly (about 100-300 ms) after that popup's domContentLoaded (needed for window.open('') + document.write popups, and for same-origin window.open(url) popups whose initial about:blank realm is reused: their only READY shows frameUrl=[non-http-url]); actions made before it may be missing; ensure-failed means it could not be attached." & vbCrLf
                stm.writeText "LEGEND | [CONTEXT-ROUTE] route=realm means a tab opened by the page (BiDi originalOpener set) gave no reply to context-targeted commands while its window realm answered (seen on Edge). Element lookup and script calls for that tab then go to its window realm; UseTrustedClick=True, native keys and file selection are unavailable there and raise an error. route=context with reason=slow-but-not-realm-only means the tab was only slow and keeps the normal route. The verdict is renewed after each navigation of that tab." & vbCrLf
                stm.writeText "LEGEND | scopeDeferred=true marks an action held until its context's scope was resolved; its [t] and at= are the original receipt times, so it may physically appear after later lines (order by [t]). [SPA-ACT] DOM sampling still covers only the recorder top context's own document (not its iframes, not popups); network lines from popups carry ctx=other:." & vbCrLf
            End If
            stm.writeText "LEGEND | [SPA-ACT] is polled from the recorder top document only. DOM changes inside iframes (same-origin included) never appear in [SPA-ACT]; an iframe action followed by no [SPA-ACT] is NOT evidence that the frame did not change." & vbCrLf
            If m_captureFrameDom Then
                stm.writeText "LEGEND | [SPA-ACT-FRAME] (frameDomActivity=True) = a DOM mutation burst inside an in-scope iframe document, pushed by that frame's user-action observer (event-based, not polled) and NOT used for idle consensus or render evidence. Coalesced per about 300 ms; at most 50 distinct entries per line (dropped=n beyond); at most 600 lines per frame document. XPaths are relative to that frame's own document (switch to its ctx before using them); inside a Shadow Root they are relative to that root, as in [SPA-ACT]; a change to the root's own children is shown as DOM:<host path>::shadow-root. Shadow Roots are followed when found on inserted elements and, while the Shadow DOM Unlocker is enabled, as soon as attachShadow creates them. Pushes from a frame whose scope was not yet resolved are discarded and counted in [FRAME-DOM-STATS] unscopedDropped." & vbCrLf
            End If
        End If
        If m_discoveryStopTabUsed Then
            stm.writeText "LEGEND | [DISCOVERY-CONTROL] marks a separate, opt-in control tab. [DISCOVERY-STOP] source=control-tab means STOP clicked; source=control-tab-closed means the tab was closed; source=time-limit means the safety maximum elapsed. Control-tab cleanup is separate; the target page DOM is unchanged." & vbCrLf
        End If
        stm.writeText "LEGEND | [RECORDER-QUEUE-STATS] (end) = recorder health. events=taken from the event FIFO while recording; parsed=JSON-parsed (reducedEvents of them from a header/cookie-stripped copy; fallbackOriginalParse=reduced copy rejected and original parsed, expected 0); fastPath=suppressed network events (script loads and excludeResources URLs/MIME types) handled without a JSON parse; maxEventFifoDepth=deepest FIFO at a drain start (limit = fifoCap, 20000 while recording; unavailable = fixed 2000); maxDispatchLagMs=largest socket-arrival-to-take delay (maxLagArrivalAt=its arrival time); lagOver1s/lagOver5s=events taken 1 s/5 s or more after arrival; maxDrainGapMs=longest pause between recorder drains; parseMs/fastPathMs=time spent parsing/fast-handling (event retrieval excluded); asyncLossSinceStart=events lost during recording. Large lag means recording itself may have shifted waits and element searches; compare with an unrecorded run before tuning timing from this log." & vbCrLf
        stm.writeText "LEGEND | fifoByteCap = the communicator FIFO byte cap while recording (LenB of retained event strings; default 32 MiB, raised to 128 MiB while recording; Collection/Variant overhead not included). maxFifoBytes = peak LenB held during this recording. fifoOverflow=n (byBytes=m): m of the n evictions happened because the byte cap, not the count cap, was reached." & vbCrLf
        stm.writeText "LEGEND | asyncLossSinceStart (transportOversize=n) = how many of the lost events were dropped at the 5 MiB transport receive cap; such requests never reach the timeline and are absent from [REQ-UNPAIRED]. fifoOverflow=n = queued events the communicator evicted, oldest first, because its event FIFO reached its count or byte limit (included in the asyncLossSinceStart total, not added to it); unavailable means the communicator does not expose that counter." & vbCrLf
        stm.writeText "LEGEND | [FIFO-PHASE] (diagnostic) marks navigate and its settle: nav-begin (just before browsingContext.navigate is sent), nav-end (response received; no recorder drain runs while it is awaited), url-stable-end, spa-end, settle-begin (settle of an adopted navigation), settle-error. overflowDelta = events the communicator FIFO evicted since the previous mark, overflowTotal = since recording started, depth = FIFO depth at that moment (not at a drain start). A nonzero delta locates the phase in which eviction happened; it does not identify which events were evicted." & vbCrLf
        stm.writeText "LEGEND | [FIFO-PHASE] phase=manual-drain (during manual recording) or phase=drain (elsewhere) is written after a recorder drain only when the FIFO evicted events since the previous such line; overflowDelta counts those evictions, so these lines show when eviction happened, including between the navigate/settle marks (whose deltas are counted separately). At most 40 such lines per recording." & vbCrLf
        If m_rqLossCauseShown Then
            stm.writeText "LEGEND | asyncLossSinceStart other causes, listed only when nonzero: parsedOversize=events larger than the 512 KiB parsed-event limit, discarded without parsing; malformed=events that were not valid JSON; dispatch=events parsed but whose handler failed. The listed causes need not add up to the total. A lost network terminal event leaves its request open in [REQ-UNPAIRED]." & vbCrLf
            stm.writeText "LEGEND | critical= (always shown with a nonzero loss) counts lost events the wrapper itself depends on: browsing-context created/destroyed, navigationStarted, download, file dialog, or events whose method could not be read. critical=0 means context tracking, download capture and file-dialog capture lost nothing; SPA idle waits count Fetch/XHR inside the page and do not depend on these events. Not covered by critical: network responses used by ArmNetworkSignal and by the HTTP status of ExecuteNavigateAndGetStatus, so a wait ending signal=net:miss next to a nonzero loss may have lost its response." & vbCrLf
        End If
        stm.writeText "LEGEND | navPollPauses (in [RECORDER-QUEUE-STATS]) counts top-level navigations during which manual [SPA-ACT] DOM sampling paused, from browsingContext.navigationStarted until the new document's READY/domContentLoaded/load (or a Back/Forward cache restore, the context closing, or a download starting). No [SPA-ACT] is sampled during a pause; user actions and network lines continue. navPauseTimeouts counts pauses that reached the 30 s cap. pollQueryFailures counts manual sampling queries that failed or hit their 2 s bound, typically one per link click when the query was sent just before the navigation began; sampling simply retries, so these are not errors by themselves." & vbCrLf
        stm.writeText "LEGEND | [REQ-UNPAIRED] tracks request hops by (request id, redirectCount), including suppressed requests. Categories are exclusive: open-at-end=still had no observed terminal event/redirect advance when recording ended; other=no terminal event observed, but later evidence (such as the next redirect hop) showed the hop was no longer open." & vbCrLf
        stm.writeText "LEGEND | Known observation (Edge): a new top-level context opened by a rel=noopener / target=_blank link may never report network.responseCompleted for its document request although its domContentLoaded/load arrive (ctx=other:...). Such a hop stays open-at-end; by itself it is NOT evidence of an unfinished wait or a too-short timeout." & vbCrLf
        stm.writeText "LEGEND | [ERR]/[BLOCK] carry request id + normalized key; if fetchError omits its URL, the recorder falls back to the beforeRequestSent id->URL/key cache (including suppressed requests). Path/matrix assignment values such as ;ord=... or /_dc_unique_id=... are stripped to name= so volatile identifiers do not fragment keys." & vbCrLf
        stm.writeText "LEGEND | ctx= on [REQ]/[RES]/[ERR]/[BLOCK]/[NAV] appears only for events outside the recorder top-level context (CONFIG recorderCtx): ctx=(empty) = no browsing context, typically a Web Worker; its Fetch/XHR is invisible to idle consensus and never enters render-evidence checks. ctx=other:<first 8 chars> = another tab or frame. No ctx= = recorder context (if recorderCtx=unresolved, only (empty) is marked)." & vbCrLf
        stm.writeText "LEGEND | [SPA-ACT] ends with n=<entries listed in this sample>; dropped=<mutation entries beyond the probe's 50-entry list> appears on overflow. Dropped content mutations still count as render evidence (render=DOM:(overflow), path unknown). [SPA-WAIT-END] changeOverflow= totals dropped entries for that wait; nonzero means its [SPA-ACT] lines are incomplete." & vbCrLf
        stm.writeText "LEGEND | [SPA-ACT]=sampled/coalesced DOM mutation burst (NOT an exhaustive event stream; absence does not prove no mutation)  [SPA-STABLE]=consensus  [SPA-WAIT-BEGIN/END]=one wait (END has achieved quiet + observed confirmation-window duration; neither is a safety-margin score)  [SUPPRESSED]=filtered-noise tally aggregated by normalized host+path; query presence '?' is retained but query parameter names/values are omitted; idle=skip|track. excludeScripts=True moves script loads (URL path ending .js/.mjs) into [SUPPRESSED]; script loads are not Fetch/XHR and never drive consensus" & vbCrLf
        stm.writeText "LEGEND | [SPA-PROBE-INITIALIZING]/[SPA-PROBE-READY]=normal first-use/new-document lazy initialization. [SPA-PROBE-UNHEALTHY]/[SPA-PROBE-RECOVERED]=a probe already verified healthy in the same document was later missing/unhealthy and recovered. Unverified samples contribute NO stability evidence; READY/RECOVERED restart the full confirmation window. WAIT-END reports probeHealthy, probeInitializations, probeRecoveries, and detectedUnhealthyMs." & vbCrLf
        stm.writeText "LEGEND | leading [t] = when the recorder/wrapper processed or observed the line (VBA poll-based, ~100ms granularity; do not over-trust sub-100ms gaps). Event-derived lines ([REQ]/[RES]/[ERR]/[BLOCK]/[NAV]/console and net [SPA-SIGNAL-HIT]) also carry at=<sec>s = socket arrival time; [t] can lag at= by seconds when events queued faster than the recorder dispatched them (event bursts such as SPA boot, or long commands such as native key input). Order by [t]; use at= for event timing. minStableMs/maxTimeoutMs above are DEFAULTS; per-action effective values appear on each [SPA-WAIT-BEGIN]." & vbCrLf
        stm.writeText "LEGEND | [SPA-SIGNAL-ARM/HIT]=completion-signal gate (type=dom|net|vis; Arm*Signal APIs). A HIT opens the gate and resets the consensus stability window. dom/vis quietAtHit is measured on the poll that detects the hit (~100ms). net HITs are event-triggered between polls, so quietAtHit=unknown; lastPolledQuietMs/sampleAgeMs are diagnostic samples only and MUST NOT be treated as quiet at the network event. [SPA-NET-TO-CONTENT] is the earliest content mutation at/after the armed net response's completion lower bound. A response completes within [lo, hi]: lo = request timings responseEnd (header receipt for streamed bodies), hi = event arrival mapped to the page clock. relation=AFTER (mutation after hi) or INDETERMINATE (inside the interval; order not determinable); delayMs=min..max is completion-to-mutation delay, widthMs=hi-lo; observedMs is only HIT-to-poll observation delay; owner is not asserted. Gated waits carry signal=<armed types> on BEGIN and hit|miss on END." & vbCrLf
        stm.writeText "LEGEND | A net arm rejects responses whose socket arrival predates ARM ([SPA-SIGNAL-STALE-SKIP]) and ignores OPTIONS by default ([SPA-SIGNAL-METHOD-SKIP]); requestMethod can restrict to a specific method. These checks do not prove a post-arm response was caused by the intended action." & vbCrLf
        stm.writeText "LEGEND | UseTrustedClick=True: [TRUSTED-HITTEST] hit=0 reason=zero-box means the target had no layout box. [TRUSTED-HITTEST-WAIT] shows the bounded re-test (outcome=laid-out: trusted click sent; timeout: node-addressed synthetic fallback follows; changed: the new miss reason, e.g. covered, is handled as usual)." & vbCrLf
        stm.writeText "LEGEND | [TRUSTED-FRAME-HITTEST] reports ancestor depth and elapsed time for the cross-context hit-test; outcome=blocked is a confirmed miss, outcome=indeterminate must not trigger synthetic fallback. Protocol/transport errors propagate; no URL/index approximation is used." & vbCrLf
        stm.writeText "LEGEND | A net arm rejects responses from another or empty browsing context ([SPA-SIGNAL-CTX-MISS]); ArmNetworkSignal allowContextless:=True additionally accepts empty-context (e.g. Web Worker) responses, logged as ctx=(empty) | contextlessOptIn=true | attribution=unverified because such a HIT cannot be tied to the owner tab." & vbCrLf
        stm.writeText "LEGEND | If a net HIT occurs before SPA-WAIT-BEGIN, the net gate is already open when the wait starts. The wait's stability window starts at SPA-WAIT-BEGIN (after the HIT), so no separate HIT reset is needed. SPA-NET-TO-CONTENT is NOT measured for such a HIT. Completion then relies on the idle/DOM-quiet/probe state observed during the wait; the net gate itself does NOT link that HIT to any specific render." & vbCrLf
        stm.writeText "LEGEND | For dom signals, count= is the cumulative number of MutationRecords observed by the armed MutationObserver from ARM until the polling cycle that first detects the HIT. The observer watches the subtree of the single target node resolved at ARM (the FIRST node matched by xpath=). Attribute mutations are included only when the ARM line shows attributes=true. count= is NOT the number of matched elements, rendered rows, page-wide mutations, or mutations attributable only to the subsequent action." & vbCrLf
        stm.writeText "LEGEND | stableWindowMs is elapsed time since the most recent of: wait start, a poll that observed the combined idle/quiet condition as false, or an explicit reset (dom/vis HIT; net HIT at the first poll that observes it, not its event timestamp; probe READY/RECOVERED; navigation reset; probe missing/unhealthy detection). It is NOT an exact post-threshold dwell time or a safety margin; the true condition may have become satisfied between polls." & vbCrLf
        stm.writeText "LEGEND | signal miss at TIMEOUT = the armed signal never arrived (selector/pattern error, action never fired, or the site produced no change). signal hit at TIMEOUT = signal arrived but post-signal quiet never settled. [SPA-SIGNAL-LOST] = navigation destroyed an armed dom/vis observer mid-wait; the gate stays closed (fail-safe) so that wait ends TIMEOUT with miss." & vbCrLf
        stm.writeText "LEGEND | At STABLE each tracked json/API seen in the wait's browsing context is checked against the latest observed content render using its completion interval [lo, hi]. [SPA-CONSENSUS-SUSPECT]=at least one response completed inside probe observation with NO content render at/after lo -> the STABLE may be premature (firstJson=<key>@<sec> is the earliest such response; note is advisory). [SPA-CONSENSUS-UNRESOLVED] verdict=INDETERMINATE (latest render inside [lo, hi]) or UNOBSERVED (no render seen, but the response may have completed before the probe started observing) = render order cannot be determined; it is NOT a failure and NOT a suspect. No line = every response had a render after hi. [SPA-CARRYOVER-NOTE]=after a SUSPECT only, the IMMEDIATELY next wait in the same browsing context showed a content render that MAY be that previous action's delayed paint. All are heads-up markers: no owner is asserted, consensus is unchanged. Confirm with an armed re-run (see section 3)." & vbCrLf
        If m_bodyCaptureRequested Or m_requestBodyCaptureRequested Then
            stm.writeText "LEGEND | BODY STORE is separate from the 5000-line timeline ring. With no explicit body patterns, JSON retrieval/logging requires BOTH the recorder top-level browsing context and Sec-Fetch-Site same-origin/same-site/none. Child-frame, cross-site, and unknown-context/site bodies are not pulled into the log. Explicit AddBodyCapturePattern entries act as the body allow-list and may intentionally override those defaults. The browser-side BiDi collector may still temporarily retain other data until cleanup." & vbCrLf
            stm.writeText "LEGEND | BODY maxPerMethodKeyMime uses an internal method + fragment-free full URL + MIME identity, separate from the public normalized key. Query values remain private but different query values count as distinct BODY capture identities; repeated requests to the same URL still share the cap." & vbCrLf
            stm.writeText "LEGEND | [BODY] may be REQUEST or RESPONSE; normalized=True means parseable XSSI/length-framed JSON was converted to a canonical json-frames envelope. Small payloads under losslessSourceMaxChars are normalized without lossy sampling. compacted=True means lossy AI structural reduction was applied (long strings summarized and/or large arrays/objects sampled). truncated=True means the final result still exceeded maxLoggedChars and only its prefix was written." & vbCrLf
            stm.writeText "LEGEND | normalized=True or compacted=True means BODY content is not byte-for-byte raw. AI normalization/compaction preserves structural/value samples; sourceChars is retrieved text length and loggedChars is final output length." & vbCrLf
            stm.writeText "LEGEND | BODY selection happens at Stop, not on arrival: up to maxCandidates metadata entries are kept and maxCount bodies are pulled by priority evidence (SUSPECT/UNRESOLVED response) > pattern (explicit AddBodyCapturePattern) > wait (arrived during a recorded SPA wait or within 1.5s before it) > other, newest first within a priority; output stays in arrival order. priority= and at= appear on [BODY]/[BODY-MISS]. at= is the socket arrival time (s); timeline [..s] stamps are recorder dispatch time and can lag arrival by seconds when events queued faster than they were dispatched." & vbCrLf
            stm.writeText "LEGEND | [BODY-SKIP] means getData was deliberately not called (redirect, oversize, per-identity cap, candidate-index cap, or unselected at Stop). [BODY-MISS] means a selected getData pull failed; unavailable commonly means data was not retained/was evicted. Missing body data must NOT be interpreted as an empty response body." & vbCrLf
            stm.writeText "LEGEND | [BODY-STATS] summarizes captured/normalized/compacted/truncated/miss/skip outcomes for quick review; detailed [BODY], [BODY-SKIP], and [BODY-MISS] lines remain authoritative." & vbCrLf
        End If
        stm.writeText vbCrLf
        stm.writeText "=== ANALYSIS REQUEST (for AI) ===" & vbCrLf
        If m_captureUserActions Then
            stm.writeText "Using ONLY the data in this log, produce four things for THIS site:" & vbCrLf
        Else
            stm.writeText "Using ONLY the data in this log, produce three things for THIS site:" & vbCrLf
        End If
        stm.writeText vbCrLf
        stm.writeText "1) Network config suggestions" & vbCrLf
        stm.writeText "   - IGNORE (bidi.AddIdleIgnoreNetworkPattern): background telemetry / high-freq APIs that" & vbCrLf
        stm.writeText "     should NOT gate the SPA idle wait. IGNORE is non-destructive (the request still fires)," & vbCrLf
        stm.writeText "     so it is the safe default for first-party telemetry (e.g. /log, generate_204, autocomplete)." & vbCrLf
        stm.writeText "   - BLOCK (bidi.ExecuteEnableResourceBlocking): ONLY requests safe to kill (third-party" & vbCrLf
        stm.writeText "     ads/analytics/trackers, or bulk resources not needed). BLOCK is page-altering. NEVER block" & vbCrLf
        stm.writeText "     hosts that also serve app code/content (e.g. a CDN serving the page's JS), auth/SSO" & vbCrLf
        stm.writeText "     endpoints, or anything page logic depends on. If unsure -> IGNORE, not BLOCK." & vbCrLf
        stm.writeText "   - Derive patterns from URLs ACTUALLY seen below (do not guess). '*' = wildcard ""contains"";" & vbCrLf
        stm.writeText "     no '*' = literal substring. Do not over-broaden (use ""/log?"" literal, NOT ""*/log*"", which" & vbCrLf
        stm.writeText "     would also match /login). Match what was observed (e.g. generate_204, not gen_204)." & vbCrLf
        stm.writeText "     Timeline [REQ]/[RES] normalized keys preserve query parameter names but strip values (except" & vbCrLf
        stm.writeText "     rpcids and operation-name action values), so patterns such as year= can be derived without" & vbCrLf
        stm.writeText "     exposing the original query value." & vbCrLf
        stm.writeText "     [SUPPRESSED] intentionally aggregates more coarsely by normalized host+path plus query presence" & vbCrLf
        stm.writeText "     only; use [REQ]/[RES] when query parameter names matter for a suggested pattern." & vbCrLf
        stm.writeText vbCrLf
        stm.writeText "2) Wait-time assessment" & vbCrLf
        stm.writeText "   - Consensus uses current network-idle + DOM-quiet>=minStableMs AND a poll-based" & vbCrLf
        stm.writeText "     stable-window timer. stableWindowMs begins at the first sampled poll that satisfies the" & vbCrLf
        stm.writeText "     combined condition after WAIT-BEGIN or after any false poll / explicit reset; unsampled" & vbCrLf
        stm.writeText "     time never contributes to the confirmation window. Explicit resets include" & vbCrLf
        stm.writeText "     dom/vis HIT; net HIT at the first poll that observes it, not its event timestamp;" & vbCrLf
        stm.writeText "     probe READY/RECOVERED; navigation reset; probe missing/unhealthy detection." & vbCrLf
        stm.writeText "     Because the true threshold crossing occurs between polls, stableWindowMs is NOT an exact" & vbCrLf
        stm.writeText "     post-threshold dwell time or a safety margin. Its amount above minStableMs is largely" & vbCrLf
        stm.writeText "     polling phase/overshoot. Do NOT rank or tune waits from that difference." & vbCrLf
        stm.writeText "   - Probe health is fail-safe. Every SPA stability evaluation requires a freshly verified healthy" & vbCrLf
        stm.writeText "     probe sample; navigation/unsampled periods contribute NO stability evidence. INITIALIZING/READY" & vbCrLf
        stm.writeText "     is normal first-use/new-document setup. UNHEALTHY/RECOVERED is reserved for a probe already" & vbCrLf
        stm.writeText "     verified healthy in the same document. READY/RECOVERED restart the full confirmation window." & vbCrLf
        stm.writeText "     At WAIT-END, probeHealthy=true is required for a trustworthy STABLE; otherwise flag error-state." & vbCrLf
        stm.writeText "   - detectedUnhealthyMs starts at the first OBSERVED unhealthy sample, not at the unknown instant the" & vbCrLf
        stm.writeText "     probe may actually have disappeared. probeInitializations/probeRecoveries are diagnostics, not" & vbCrLf
        stm.writeText "     failures by themselves. Do not infer total probe-absence duration from detectedUnhealthyMs." & vbCrLf
        stm.writeText "   - Check elapsedMs vs maxTimeoutMs (headroom). Any TIMEOUT/HALT = wait too short or a real stall." & vbCrLf
        stm.writeText "   - Discovery recording keeps GLOBAL network.responseCompleted subscribed through navigation URL-stability." & vbCrLf
        stm.writeText "     Use [REQ-UNPAIRED] open-at-end/other to classify remaining unmatched request hops." & vbCrLf
        stm.writeText "   - Long elapsed caused by slow server responses is NOT a threshold problem; do not raise" & vbCrLf
        stm.writeText "     minStableMs for that. Infer server latency from the timestamp gaps between consecutive" & vbCrLf
        stm.writeText "     [RES]/[NAV] lines (per-request dur is not recorded; see LEGEND)." & vbCrLf
        stm.writeText "   - Gated waits ([SPA-WAIT-BEGIN] carries signal=): a TIMEOUT with signal=..:miss is NOT a" & vbCrLf
        stm.writeText "     threshold problem -- do not suggest raising minStableMs for it; fix the armed selector/" & vbCrLf
        stm.writeText "     pattern or the action instead. For vis HITs, quietAtHit is measured at poll time. For" & vbCrLf
        stm.writeText "     net HITs, quietAtHit=unknown by design: lastPolledQuietMs/sampleAgeMs are stale-sample" & vbCrLf
        stm.writeText "     diagnostics only and MUST NOT be used to infer a settle-to-render gap. If a" & vbCrLf
        stm.writeText "     [SPA-NET-TO-CONTENT] line exists, delayMs=min..max bounds the delay from response completion" & vbCrLf
        stm.writeText "     to the first content mutation; relation=INDETERMINATE means the order itself is not determinable." & vbCrLf
        stm.writeText "     observedMs is only the later poll-observation delay and may be much larger when polling or" & vbCrLf
        stm.writeText "     recorder-queue work is delayed. A delayMs max near/above minStableMs is a warning/uncertain" & vbCrLf
        stm.writeText "     zone, not proof of early completion. Prefer a stable content/visibility gate or a larger" & vbCrLf
        stm.writeText "     per-action minStableMs when capture correctness matters. For dom HITs, quietAtHit is" & vbCrLf
        stm.writeText "     structurally near zero because the hit itself is a mutation." & vbCrLf
        stm.writeText vbCrLf
        stm.writeText "3) Settle-to-render suspicion check (early-STABLE warning; the tool pre-computes this)" & vbCrLf
        stm.writeText "   - The tool already emits these advisory markers; you do NOT re-derive them by pairing:" & vbCrLf
        stm.writeText "     [SPA-CONSENSUS-SUSPECT] = this wait hit STABLE while a tracked json/API it saw produced" & vbCrLf
        stm.writeText "       no content render -> treat that STABLE as possibly premature (NOT clean for capture)." & vbCrLf
        stm.writeText "     [SPA-CONSENSUS-UNRESOLVED] = the render order could not be determined from the network" & vbCrLf
        stm.writeText "       completion interval (INDETERMINATE) or observation window (UNOBSERVED); not a suspect." & vbCrLf
        stm.writeText "     [SPA-CARRYOVER-NOTE] = the immediately next wait in the same browsing context then showed a content render that MAY be" & vbCrLf
        stm.writeText "       the previous action's delayed paint. It is a heads-up, not an attribution." & vbCrLf
        stm.writeText "   - Deliberately NOT provided: an exact OWNER-ATTRIBUTED settle-to-render gap or a pairing" & vbCrLf
        stm.writeText "     proving which json produced which render. Network completion is an interval, not a point:" & vbCrLf
        stm.writeText "     [SPA-NET-TO-CONTENT] gives a delay range for an explicitly armed net signal, and" & vbCrLf
        stm.writeText "     owner=not-asserted remains important." & vbCrLf
        stm.writeText "   - The check is adjacent-wait only: a hint lives for exactly ONE following wait, so a SUSPECT" & vbCrLf
        stm.writeText "     with no NOTE in the very next wait is not chased further. Absence of a NOTE is not 'safe'." & vbCrLf
        stm.writeText "   - Absence of [SPA-CONSENSUS-SUSPECT] does NOT prove render safety, especially when the relevant" & vbCrLf
        stm.writeText "     json/API response or net HIT occurred before SPA-WAIT-BEGIN. BODY STORE presence proves capture," & vbCrLf
        stm.writeText "     not response-to-render timing; do not use BODY ordering in this saved log as temporal proof." & vbCrLf
        stm.writeText "   - Before treating a SUSPECT firstJson as render-producing work, check whether it looks like" & vbCrLf
        stm.writeText "     telemetry/beacon/browser-metadata traffic. If so, prefer an IGNORE suggestion for that" & vbCrLf
        stm.writeText "     observed endpoint; idle=skip responses do not create SUSPECT state." & vbCrLf
        stm.writeText "   - For an app/content API SUSPECT/NOTE (do NOT just raise minStableMs on an ungated wait):" & vbCrLf
        stm.writeText "     re-run with an explicit gate from observed lines to confirm and to get the real timing --" & vbCrLf
        stm.writeText "       bidi.ArmContentSignal ""<a stable, value-identifying xpath informed by [SPA-ACT]>""" & vbCrLf
        stm.writeText "       and/or bidi.ArmNetworkSignal ""<substring of the SUSPECT's firstJson key>""." & vbCrLf
        stm.writeText "     [SPA-ACT] is sampled/coalesced rather than exhaustive; avoid dynamic IDs when the log" & vbCrLf
        stm.writeText "     shows them changing across otherwise similar UI states. Prefer stable attributes." & vbCrLf
        stm.writeText "     With net+content armed, the HITs provide cleaner action-scoped evidence than ungated inference," & vbCrLf
        stm.writeText "     but they still do NOT prove that a specific network response caused a specific render." & vbCrLf
        stm.writeText "     Fallback: on a net-armed wait with no stable DOM selector, an observed" & vbCrLf
        stm.writeText "     NET-TO-CONTENT delayMs max near/above minStableMs can justify a more conservative per-action" & vbCrLf
        stm.writeText "     minStableMs, but include poll uncertainty rather than treating observedMs as exact." & vbCrLf
        stm.writeText "   - Beware a stale render tripping a naive gate: arming a bare content xpath can HIT on the" & vbCrLf
        stm.writeText "     PREVIOUS action's late paint. Prefer a value-identifying selector for the expected content." & vbCrLf
        stm.writeText vbCrLf
        stm.writeText "Per-line features to use: id (same id across a redirect chain), key (normalized endpoint)," & vbCrLf
        stm.writeText "idle (skip|track), [SPA-ACT] (sampled/coalesced DOM mutation evidence), [SUPPRESSED] (filtered-noise tally aggregated by normalized host+path plus query presence; each key carries idle=skip|track)." & vbCrLf
        stm.writeText "Exact-value rule for automation code: normalized URL key= entries such as name= may have had their values stripped; [NAV] fragments are redacted, and valueLen= is not input text." & vbCrLf
        stm.writeText "Use [NAV-TARGET] when present for the caller-supplied navigation URL. For any missing URL values, fragments, or typed input text, ASK THE USER; do not silently omit, substitute, or infer them." & vbCrLf
        If m_bodyCaptureRequested Or m_requestBodyCaptureRequested Then
            stm.writeText "If BODY STORE is present, correlate RESPONSE to [RES] and REQUEST to [REQ] by the same ShortId + key. Treat [BODY-SKIP]/[BODY-MISS] as capture outcomes, not evidence that the HTTP body was empty. With default patterns, child-frame/cross-site/unknown-scope JSON is intentionally skipped; explicit body patterns are an opt-in allow-list override." & vbCrLf
        stm.writeText "For multiplexed POST endpoints that reuse the same normalized key, one captured BODY is only one call sample. If additional calls are [BODY-SKIP] reason=cap or unselected, do NOT assume they used the same operation, payload, or response semantics." & vbCrLf
            stm.writeText "A BODY with normalized=True is a canonical AI-oriented representation, not byte-for-byte raw. Small framed bodies below losslessSourceMaxChars are normalized without lossy sampling (compacted=False). compacted=True means some detail may be summarized/sampled; <LONG_STRING len=N>, __ai_omitted_items, and __ai_omitted_members explicitly mark that loss. __ai_envelope__=json-frames marks normalized XSSI/length-framed JSON, and __ai_embedded_json__ marks a JSON string expanded structurally; do not infer omitted values." & vbCrLf
            stm.writeText "Use [BODY-STATS] as the quick outcome summary before inspecting individual BODY records." & vbCrLf
        End If
        If m_captureUserActions Then
            stm.writeText vbCrLf & "4) Reconstruct manual actions from [USER-ACTION] as unverified hints" & vbCrLf
            stm.writeText "   - Use element/ancestor/child/shadowHost attributes and visible text as locator candidates; verify against the live DOM and beware hidden duplicates." & vbCrLf
            stm.writeText "   - An id that looks generated (UUID-like, long hex, or long digit runs) may change on every page load; prefer visible text or stable attributes for such elements." & vbCrLf
            stm.writeText "   - class names are often shared by many elements, generated at build time, or changed by state (active, disabled). Use one only when id, text and other attributes do not single out the element, combined with them, and match a whole name: contains(concat(' ',normalize-space(@class),' '),' name ')." & vbCrLf
            stm.writeText "   - Recorded clicks are real (trusted) mouse clicks, but ExecuteClick defaults to a synthetic element.click(). If a replayed click does not produce the change the recording shows after its CONFIRM ([SPA-ACT]/[NAV]), set bidi.UseTrustedClick = True for that click." & vbCrLf
            stm.writeText "   - href/src in [USER-ACTION] are resolved and sanitized, not literal DOM attributes. Never build an exact @href XPath from them; prefer ancestor IDs, visible text, or a distinctive path segment verified against the live DOM." & vbCrLf
            stm.writeText "   - Treat valueLen as a length only. selectedText is the capped visible label of a select choice (not its value attribute); review for personal data. Ask the user for exact typed input values and any full URLs required by replay." & vbCrLf
            stm.writeText "   - Only controls the user operated are logged. Values left at their defaults (year, range, options) are NOT in this log. If such a value affects the result, ASK THE USER; do not infer it from calendar labels or button text." & vbCrLf
            stm.writeText "   - A change event may fire on blur, during or after the next pointerdown. Infer editing order using earlier focusin/pointerdown clues and context; do not treat change order as keystroke order." & vbCrLf
            stm.writeText "   - For iframe actions, use ctx and ctxUrl as context hints; frameUrl may become a writer URL after document.open(), and neither URL alone proves a frame locator. Verify the live context tree before replay; a frameUrl does not form a cross-frame XPath. Timing proximity alone does not prove causality." & _
                          IIf(m_capturePopupActions, " Popup/new-tab actions are covered only for contexts listed by [USER-ACTION-SCOPE] status=added; switch to that ctx before replaying them.", " New popup windows outside the recorder top context are not covered.") & vbCrLf
        End If
        If m_recPromptLineCount > 0 Then
            stm.writeText vbCrLf & "JS dialogs ([USER-PROMPT-OPENED] lines are present) -- rules for replay code:" & vbCrLf
            stm.writeText "   - Create the session with caps.SetUnhandledPromptBehavior svbaIgnore before driver.OpenBrowser. With the default behavior the browser dismisses the dialog before VBA can answer it." & vbCrLf
            stm.writeText "   - The action that opens a dialog does not return until the dialog closes, so ExecuteHandleUserPrompt cannot follow it. Arm the answer immediately before that action (the action just before [USER-PROMPT-OPENED]):" & vbCrLf
            stm.writeText "       bidi.ArmUserPromptAnswer <accepted of the matching [USER-PROMPT-CLOSED]>[, ""<prompt text>""]" & vbCrLf
            stm.writeText "       <the action>" & vbCrLf
            stm.writeText "       If Not bidi.WaitUserPromptAnswer() Then Debug.Print bidi.UserPromptAnswerStatus" & vbCrLf
            stm.writeText "       bidi.DisarmUserPromptAnswer   ' also in the error handler, so no armed answer is left behind" & vbCrLf
            stm.writeText "   - Copy accepted= only when the OPENED line shows handler=ignore. For handler=accept/dismiss the value came from the session setting; ask the user which answer is intended." & vbCrLf
            stm.writeText "   - Pass a text only for type=prompt whose CLOSED line has userTextLen. The log carries the length only: ASK THE USER for the text." & vbCrLf
            stm.writeText "   - ctx=other:... marks a dialog from a frame or another tab. An arm covers its tab and the frames that tab has when armed; for a dialog in another tab, pass that tab's context id as the third argument (contextId). An arm that no dialog consumes leaves the action waiting until its command timeout (Err 604) with the dialog still open." & vbCrLf
        End If
        stm.writeText "=== END REQUEST ===" & vbCrLf
        stm.writeText "--------------------------------------------------------" & vbCrLf

        Dim logItem As Variant
        For Each logItem In m_recorderLogs
            stm.writeText logItem & vbCrLf
        Next logItem

        If (m_bodyCaptureRequested Or m_requestBodyCaptureRequested) And Not bodyStoreOutput Is Nothing Then
            If bodyStoreOutput.Count > 0 Then
                stm.writeText vbCrLf
                Dim bodyItem As Variant
                For Each bodyItem In bodyStoreOutput
                    stm.writeText CStr(bodyItem) & vbCrLf
                Next bodyItem
            End If
        End If

        stm.position = 0
        stm.Type = 1                      ' adTypeBinary
        stm.position = 3                  ' skip EF BB BF
        Dim utf8Bytes() As Byte
        utf8Bytes = stm.Read
        stm.Close

        Set outStm = New ADODB.Stream
        outStm.Type = 1                   ' adTypeBinary
        outStm.Open
        outStm.Write utf8Bytes
        outStm.SaveToFile filePath, 2     ' adSaveCreateOverWrite
        outStm.Close
    End If

    Set m_recorderLogs = Nothing
    Set m_recSuppByKey = Nothing
    Set m_recRequestUrlById = Nothing
    Set m_recRequestKeyById = Nothing
    m_recSuppOverflowCount = 0
    m_discoveryDomCaptureEnabled = False
    m_discoveryManualPumpActive = False
    m_discoveryDomContextId = vbNullString
    m_nextDiscoveryDomPollMs = 0#
    ClearDiscoveryNavPause
    ClearDiscoveryPromptPause
    m_captureUserActions = False
    m_captureFrameDom = False
    ResetPopupActionScopeState
    m_actionSessionToken = vbNullString
    Set m_userActionReadyRealmByContext = Nothing
    Set m_userActionSeenPushKeys = Nothing
    ResetUserActionSeqState False
    Set m_userActionCtxUrlByRealm = Nothing
    Set m_userActionLastDclRealmByContext = Nothing
    Set m_userActionContextUrlByContext = Nothing
    Set m_userActionPendingRebind = Nothing

    ResetDiscoveryBodyRunState
    ResetRecorderRequestHopRunState

    If shouldWriteDiscoveryOutput Then
        Debug.Print "BiDi Recorder: Log saved to " & filePath
    End If

    Exit Sub

StopFailed:
    ' Preserve the primary Stop/Save error before leaving VBA's active handler.
    stopErrNumber = Err.Number
    stopErrSource = Err.source
    stopErrDescription = Err.description
    Resume StopFailedCleanup

StopFailedCleanup:
    ' Stop/Save is terminal for the current recording attempt. Cleanup must be
    ' best-effort and must never replace the original failure (for example,
    ' a locked output file). BODY STORE output already materialized in local
    ' memory cannot be recovered after this procedure exits, so callers should
    ' treat the raised save error as authoritative.
    On Error Resume Next

    If Len(m_userActionPreloadScriptId) > 0 Then StopDiscoveryUserActionPreload
    If Not stm Is Nothing Then stm.Close
    If Not outStm Is Nothing Then outStm.Close

    m_isRecording = False
    RestoreRecorderFifoCap False

    Dim stopBodyCleanupFailure As String
    Call ReleaseBodyDataCollectorBestEffort(stopBodyCleanupFailure)

    Dim stopRequestBodyCleanupFailure As String
    Call ReleaseRequestBodyDataCollectorBestEffort(stopRequestBodyCleanupFailure)

    Set m_recorderLogs = Nothing
    Set m_recSuppByKey = Nothing
    Set m_recRequestUrlById = Nothing
    Set m_recRequestKeyById = Nothing
    m_recSuppOverflowCount = 0
    m_discoveryDomCaptureEnabled = False
    m_discoveryManualPumpActive = False
    m_discoveryDomContextId = vbNullString
    m_nextDiscoveryDomPollMs = 0#
    ClearDiscoveryNavPause
    ClearDiscoveryPromptPause
    m_captureUserActions = False
    m_captureFrameDom = False
    ResetPopupActionScopeState
    m_actionSessionToken = vbNullString
    Set m_userActionReadyRealmByContext = Nothing
    Set m_userActionSeenPushKeys = Nothing
    ResetUserActionSeqState False
    Set m_userActionCtxUrlByRealm = Nothing
    Set m_userActionLastDclRealmByContext = Nothing
    Set m_userActionContextUrlByContext = Nothing
    Set m_userActionPendingRebind = Nothing

    ResetDiscoveryBodyRunState
    ResetRecorderRequestHopRunState

    On Error GoTo 0

    If stopErrNumber = 0 Then stopErrNumber = ERR_ACTION_FAILED
    If Len(stopErrSource) = 0 Then stopErrSource = "BiDi:StopAndSaveDiscoveryLog"
    If Len(stopErrDescription) = 0 Then stopErrDescription = "Discovery Log stop/save failed."

    Err.Raise stopErrNumber, stopErrSource, stopErrDescription
End Sub

Public Property Get DiscoveryStopRequested() As Boolean
    DiscoveryStopRequested = m_discoveryStopRequested
End Property

' Creates one separate tab; no elements/scripts are added to the target site.
' Must be called after StartDiscoveryLog and target navigation, before RecordEventsForSeconds.
Public Function OpenDiscoveryStopTab() As String
    If Not m_isRecording Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:OpenDiscoveryStopTab", _
                  "Call StartDiscoveryLog first."
    End If
    If Len(m_recorderTopContextId) = 0 Or Len(m_actionSessionToken) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:OpenDiscoveryStopTab", _
                  "Recorder top context/token is unavailable."
    End If
    If Len(m_discoveryStopTabContextId) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:OpenDiscoveryStopTab", _
                  "A recorder control tab already exists."
    End If

    Dim newCtx As String
    Dim response As String
    Dim js As String
    Dim params As Dictionary
    On Error GoTo OpenFailed

    newCtx = ExecuteCreateContext(ContextTypeTab)
    ' The session token contains decimal timestamp digits only. Source context is checked on receipt.
    js = "const stopCode='" & DISCOVERY_STOP_PUSH_PREFIX & m_actionSessionToken & "';"
    js = js & "document.title='BiDi Recorder - Stop';"
    js = js & "document.documentElement.style.cssText='background:#f1f5f9';"
    js = js & "document.body.replaceChildren();"
    js = js & "document.body.style.cssText='font:18px Segoe UI,Arial,sans-serif;margin:8vh auto;max-width:560px;text-align:center;color:#182436';"
    js = js & "const box=document.createElement('div');"
    js = js & "box.style.cssText='background:white;padding:42px 32px;border-radius:16px;box-shadow:0 4px 22px #0002';"
    js = js & "const h=document.createElement('h1');h.textContent='BiDi Recorder';box.appendChild(h);"
    js = js & "const p=document.createElement('p');"
    js = js & "p.textContent='Use the other tab to record. Return here when finished.';box.appendChild(p);"
    js = js & "const b=document.createElement('button');b.type='button';"
    js = js & "b.textContent='STOP RECORDING';"
    js = js & "b.style.cssText='background:#b91c1c;color:white;border:0;border-radius:9px;padding:19px 32px;font:bold 20px Arial;cursor:pointer';"
    js = js & "b.addEventListener('click',()=>{if(b.disabled)return;b.disabled=true;"
    js = js & "b.textContent='Stop requested...';console.info(stopCode);});"
    js = js & "box.appendChild(b);document.body.appendChild(box);return true;"
    response = CallScript(js, Nothing, newCtx, Silent:=True, allowAmbiguousRetry:=False)

    ' A new tab may become active on creation. Return focus to the recording target.
    Set params = New Dictionary
    params.Add "context", m_recorderTopContextId
    response = ExecuteBiDiCommand("browsingContext.activate", params, True, _
                                  allowAmbiguousRetry:=False, allowRecoveryRetry:=False, _
                                  allowContextRetarget:=False)
    Call ValidateProtocolResponse(response, "browsingContext.activate")

    m_discoveryStopTabToken = m_actionSessionToken
    m_discoveryStopTabContextId = newCtx
    m_discoveryStopRequested = False
    m_discoveryStopTabDestroyed = False
    m_discoveryStopTabUsed = True
    PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & _
                     "s] [DISCOVERY-CONTROL] status=ready | ctx=" & newCtx & _
                     " | scope=separate-tab | timeout=RecordEventsForSeconds"
    OpenDiscoveryStopTab = newCtx
    Exit Function

OpenFailed:
    Dim failNumber As Long, failSource As String, failMessage As String
    failNumber = Err.Number: failSource = Err.source: failMessage = Err.description
    Resume OpenCleanup

OpenCleanup:
    On Error Resume Next
    If Len(newCtx) > 0 Then response = ExecuteCloseContext(newCtx)
    m_discoveryStopTabToken = vbNullString
    m_discoveryStopTabContextId = vbNullString
    m_discoveryStopRequested = False
    m_discoveryStopTabDestroyed = False
    On Error GoTo 0
    Err.Raise failNumber, failSource, failMessage
End Function

' Close just the controller tab. Do not stop the recording or the browser session here.
Public Sub CloseDiscoveryStopTab()
    Dim ctx As String: ctx = m_discoveryStopTabContextId
    If Len(ctx) = 0 Then Exit Sub
    Dim wasDestroyed As Boolean: wasDestroyed = m_discoveryStopTabDestroyed
    m_discoveryStopTabContextId = vbNullString
    m_discoveryStopTabToken = vbNullString
    m_discoveryStopTabDestroyed = False
    ' No close command for a tab whose contextDestroyed was already observed.
    If wasDestroyed Then Exit Sub
    Dim ignored As String
    ignored = ExecuteCloseContext(ctx)
End Sub

Public Sub RecordEventsForSeconds(ByVal seconds As Long)
    If seconds <= 0 Then Exit Sub

    ' Arm the handler and validate socket_ before starting the timed recorder loop.
    On Error GoTo ErrorHandler

    If socket_ Is Nothing Then
        Err.Raise 91, "BiDi:RecordEventsForSeconds", "Socket object is not available."
    End If

    Dim startMs As Double: startMs = socket_.nowMs()
    Dim durationMs As Double: durationMs = CDbl(seconds) * 1000#

    ' Only this explicit manual pump is allowed to drain the SPA probe for Discovery DOM logs.
    ' Other ProcessRecorderQueue callers (download/navigation/file-dialog/etc.) therefore retain
    ' the pre-existing SPA diagnostic behavior even while Discovery recording is enabled.
    m_discoveryManualPumpActive = (m_isRecording And m_discoveryDomCaptureEnabled)

    Do While (socket_.nowMs() - startMs) < durationMs
        ProcessRecorderQueue
        If Len(m_discoveryStopTabContextId) > 0 Then
            If m_discoveryStopRequested Then Exit Do
        End If

        If durationMs > 5000 Then
            socket_.PumpMessages 100
            socket_.YieldExecution 100, False
        Else
            socket_.YieldExecution 100, True
        End If
    Loop

    If Len(m_discoveryStopTabContextId) > 0 And Not m_discoveryStopRequested Then
        ' One last queue drain prevents a near-deadline STOP from being mislabeled as a timeout.
        ProcessRecorderQueue
        If Not m_discoveryStopRequested Then
            PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & _
                             "s] [DISCOVERY-STOP] source=time-limit | maxSeconds=" & CStr(seconds)
        End If
    End If

cleanup:
    ' Capture the tail while the manual-pump guard is still active, then release it even on an
    ' error. These calls are best-effort and must not replace the original recorder error.
    On Error Resume Next
    If m_discoveryManualPumpActive Then
        ProcessRecorderQueueCore False
        PollDiscoverySpaActivityIfDue forceSample:=True
    End If
    m_discoveryManualPumpActive = False
    On Error GoTo 0

    ' RecordEventsForSeconds does not own m_isProcessingQueue.
    ' ProcessRecorderQueueCore is the sole normal owner and releases the lock in its own Cleanup.
    Exit Sub

ErrorHandler:
    ' Use Resume before Cleanup to deactivate VBA's active error handler; otherwise an error
    ' inside Cleanup can terminate the call stack instead of being handled.
    Debug.Print "BiDi Warning in RecordEventsForSeconds: " & Err.description
    Resume cleanup
End Sub

Public Sub ProcessRecorderQueue()
    ProcessRecorderQueueCore False
    NoteFifoOverflowAfterDrain

    ' Only the explicit timed manual recorder can issue repair calls. Never inject
    ' from FormatAndStoreLog / ProcessRecorderQueueCore (non-reentrant dispatcher).
    If m_discoveryManualPumpActive Then RepairDiscoveryActionListeners
    ' Same rule: browsingContext.getTree for unresolved popup scope runs only here.
    If m_discoveryManualPumpActive And m_capturePopupActions Then
        ResolvePendingPopupPushesSafe False
        EnsurePopupObserversDueSafe
    End If

    ' Manual Discovery DOM sampling is intentionally outside ProcessRecorderQueueCore and is
    ' gated to RecordEventsForSeconds. Querying the SPA probe calls back through
    ' CallScript/ResolveTargetContext, which may non-blockingly drain transport events; keeping
    ' the probe poll outside m_isProcessingQueue avoids recursion and preserves one queue owner.
    PollDiscoverySpaActivityIfDue
End Sub

Private Sub DrainNonBlockingRecorderQueue(Optional ByVal skipFairnessCountCap As Boolean = False, _
                                         Optional ByVal budgetMs As Long = 0)
    ' Internal drains must remain transport-only. In particular, QuerySpaProbe -> CallScript ->
    ' ResolveTargetContext can enter here; polling Discovery DOM again would recurse.
    ' Only URL-stability heartbeat opts out of the 32-message fairness cap and passes budgetMs.
    ProcessRecorderQueueCore True, skipFairnessCountCap, budgetMs
    NoteFifoOverflowAfterDrain
End Sub

Private Sub ScheduleNextDiscoveryDomPoll(ByVal probeAvailable As Boolean)
    If socket_ Is Nothing Then
        m_nextDiscoveryDomPollMs = 0#
        Exit Sub
    End If

    If probeAvailable Then
        m_nextDiscoveryDomPollMs = socket_.nowMs() + DISCOVERY_DOM_POLL_MS
    Else
        m_nextDiscoveryDomPollMs = socket_.nowMs() + DISCOVERY_PROBE_RETRY_MS
    End If
End Sub

' ---- v7.6: pause manual DOM sampling while the sampled top-level context navigates ----
Private Function DiscoveryNavPauseTargetContext() As String
    If Len(m_discoveryDomContextId) > 0 Then
        DiscoveryNavPauseTargetContext = m_discoveryDomContextId
    Else
        DiscoveryNavPauseTargetContext = m_recorderTopContextId
    End If
End Function

' Called from DispatchGlobalEvents for every browsingContext.navigationStarted.
Private Sub NoteDiscoveryNavigationStarted(ByVal json As Object)
    On Error GoTo Done
    If Not m_isRecording Then Exit Sub
    If Not m_discoveryDomCaptureEnabled Then Exit Sub
    If socket_ Is Nothing Then Exit Sub

    Dim ctx As String: ctx = GetPathString(json, "params.context")
    If Len(ctx) = 0 Then Exit Sub
    If StrComp(ctx, DiscoveryNavPauseTargetContext(), vbBinaryCompare) <> 0 Then Exit Sub

    ' A fragment-only change keeps the document, so no load event would end the pause.
    Dim navUrl As String: navUrl = GetPathString(json, "params.url")
    If Len(m_discoveryNavPauseDocUrl) > 0 And InStr(1, navUrl, "#", vbBinaryCompare) > 0 Then
        If StrComp(StripUrlFragment(navUrl), StripUrlFragment(m_discoveryNavPauseDocUrl), vbBinaryCompare) = 0 Then Exit Sub
    End If

    If Len(m_discoveryNavPauseCtx) = 0 Then m_discoveryNavPauseCount = m_discoveryNavPauseCount + 1
    m_discoveryNavPauseCtx = ctx
    m_discoveryNavPauseSinceMs = socket_.nowMs()
Done:
End Sub

' The new document exists (READY/DCL/load), Back restored a cached page, the context closed,
' or the navigation became a download: sampling may resume at once.
Private Sub ReleaseDiscoveryNavPause(ByVal contextId As String)
    If Len(m_discoveryNavPauseCtx) = 0 Then Exit Sub
    If StrComp(contextId, m_discoveryNavPauseCtx, vbBinaryCompare) <> 0 Then Exit Sub
    ClearDiscoveryNavPause
    m_nextDiscoveryDomPollMs = 0#
End Sub

Private Sub ClearDiscoveryNavPause()
    m_discoveryNavPauseCtx = vbNullString
    m_discoveryNavPauseSinceMs = 0#
End Sub

' ---- v7.7: pause manual DOM sampling while a JS dialog is open (any context: a dialog in an
' opener-linked popup can block the sampled page as well) ----
Private Sub NoteDiscoveryPromptOpened(ByVal contextId As String)
    If Not m_isRecording Then Exit Sub
    If Len(contextId) = 0 Then Exit Sub
    If m_discoveryPromptOpenCtxs Is Nothing Then Set m_discoveryPromptOpenCtxs = New Dictionary
    If m_discoveryPromptOpenCtxs.Count = 0 And m_discoveryDomCaptureEnabled And _
       m_discoveryManualPumpActive Then m_discoveryPromptPauseCount = m_discoveryPromptPauseCount + 1
    m_discoveryPromptOpenCtxs(contextId) = True
End Sub

' Dialog closed, or its context was destroyed.
Private Sub NoteDiscoveryPromptEnded(ByVal contextId As String)
    If m_discoveryPromptOpenCtxs Is Nothing Then Exit Sub
    If Not m_discoveryPromptOpenCtxs.Exists(contextId) Then Exit Sub
    m_discoveryPromptOpenCtxs.Remove contextId
    If m_discoveryPromptOpenCtxs.Count = 0 Then m_nextDiscoveryDomPollMs = 0#
End Sub

Private Function DiscoveryPromptOpenCount() As Long
    If m_discoveryPromptOpenCtxs Is Nothing Then Exit Function
    DiscoveryPromptOpenCount = m_discoveryPromptOpenCtxs.Count
End Function

Private Sub ClearDiscoveryPromptPause()
    Set m_discoveryPromptOpenCtxs = Nothing
End Sub

' browsingContext.userPromptOpened / userPromptClosed. Message, default value and typed text are
' reduced to lengths; the typed text itself is never logged.
Private Sub HandleUserPromptEvent(ByVal method As String, ByVal json As Object)
    Dim p As Object
    Set p = GetPathObject(json, "params")
    If p Is Nothing Then Exit Sub

    Dim ctx As String
    Call TryGetScalarTextField(p, "context", ctx)

    Dim line As String
    If method = "browsingContext.userPromptOpened" Then
        NoteDiscoveryPromptOpened ctx
        line = "[USER-PROMPT-OPENED] type=" & PromptEventText(p, "type") & _
               " | handler=" & PromptEventText(p, "handler") & _
               " | messageLen=" & CStr(Len(PromptEventText(p, "message"))) & _
               " | defaultValueLen=" & CStr(Len(PromptEventText(p, "defaultValue")))
    Else
        NoteDiscoveryPromptEnded ctx
        line = "[USER-PROMPT-CLOSED] type=" & PromptEventText(p, "type") & _
               " | accepted=" & PromptEventBool(p, "accepted")
        If p.Exists("userText") Then
            line = line & " | userTextLen=" & CStr(Len(PromptEventText(p, "userText")))
        End If
    End If
    line = line & PromptContextSuffix(ctx)

    If m_debugMode Then Debug.Print "BiDi: " & line
    If m_isRecording Then
        m_recPromptLineCount = m_recPromptLineCount + 1
        PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & "s] " & line & EventArrivalSuffix()
    End If
End Sub

' Same marking rule as network lines: unmarked = the recorder top-level context.
Private Function PromptContextSuffix(ByVal contextId As String) As String
    If Len(contextId) = 0 Then
        PromptContextSuffix = " | ctx=(empty)"
    ElseIf Len(m_recorderTopContextId) > 0 And m_isRecording Then
        If StrComp(contextId, m_recorderTopContextId, vbBinaryCompare) <> 0 Then _
            PromptContextSuffix = " | ctx=other:" & Left$(contextId, 8)
    ElseIf Not m_isRecording Then
        PromptContextSuffix = " | ctx=" & Left$(contextId, 8)
    End If
End Function

Private Function PromptEventText(ByVal p As Object, ByVal key As String) As String
    On Error GoTo Done
    If Not p.Exists(key) Then Exit Function
    If IsObject(p(key)) Then Exit Function
    If IsNull(p(key)) Then Exit Function
    PromptEventText = CStr(p(key))
Done:
End Function

Private Function PromptEventBool(ByVal p As Object, ByVal key As String) As String
    On Error GoTo Unknown
    If Not p.Exists(key) Then GoTo Unknown
    If VarType(p(key)) <> vbBoolean Then GoTo Unknown
    PromptEventBool = IIf(p(key), "true", "false")
    Exit Function
Unknown:
    PromptEventBool = "(unknown)"
End Function

Private Sub PollDiscoverySpaActivityIfDue(Optional ByVal forceSample As Boolean = False)
    If Not m_isRecording Then Exit Sub
    If Not m_discoveryDomCaptureEnabled Then Exit Sub
    If Not m_discoveryManualPumpActive Then Exit Sub

    ' Never drain the shared SPA probe changeList while MasterWaitEngine owns a wait. The normal
    ' SPA-wait path must remain the sole consumer in that case so consensus/render diagnostics
    ' are bit-for-bit unaffected by enabling Discovery recording.
    If m_waitStackDepth > 0 Then Exit Sub
    If socket_ Is Nothing Then Exit Sub

    Dim nowMs As Double: nowMs = socket_.nowMs()
    If Not forceSample Then
        If m_nextDiscoveryDomPollMs > 0# And nowMs < m_nextDiscoveryDomPollMs Then Exit Sub
    End If

    ' Pick up a navigationStarted that arrived after this pump's queue drain (transport-only).
    DrainNonBlockingRecorderQueue
    If Not m_isRecording Or socket_ Is Nothing Then Exit Sub
    nowMs = socket_.nowMs()

    ' Applies to forceSample too: the tail sample at Stop must not hang on a navigating page.
    If Len(m_discoveryNavPauseCtx) > 0 Then
        If nowMs - m_discoveryNavPauseSinceMs < DISCOVERY_NAV_POLL_PAUSE_MAX_MS Then Exit Sub
        m_discoveryNavPauseTimeouts = m_discoveryNavPauseTimeouts + 1
        ClearDiscoveryNavPause
    End If

    ' An open JS dialog blocks page scripts; a probe query would only run into its 2 s bound.
    If DiscoveryPromptOpenCount() > 0 Then Exit Sub

    Dim probeReady As Boolean
    probeReady = CaptureDiscoverySpaActivity(m_discoveryDomContextId)
    ScheduleNextDiscoveryDomPoll probeReady
End Sub

' Poll the existing SPA probe for manual Discovery recording. QuerySpaProbe drains changeList
' even from an unhealthy probe, so changes are consumed before recovery. discardChanges is used
' only when StartDiscoveryLog establishes the baseline; it prevents pre-recording mutations from
' being attributed to the first manual action. This routine never evaluates SPA consensus.
Private Function CaptureDiscoverySpaActivity(ByRef targetCtx As String, _
                                             Optional ByVal discardChanges As Boolean = False) As Boolean
    On Error GoTo ProbeUnavailable

    If Len(targetCtx) = 0 Then targetCtx = ResolveTargetContext(vbNullString)
    If Len(targetCtx) = 0 Then GoTo ProbeUnavailable

    Dim probe As Dictionary
    If m_discoveryManualPumpActive And Not discardChanges Then
        Set probe = QuerySpaProbeForDiscoveryPoll(targetCtx)
    Else
        Set probe = QuerySpaProbe(targetCtx)
    End If

    If Not discardChanges Then ProcessDiscoverySpaProbeChanges probe
    LogInvalidProbeSelectors probe, targetCtx

    If IsSpaProbeReady(probe) Then
        MarkProbeKnownReadyForDocument targetCtx
        If Not IsProbeFilterCurrent(targetCtx) Then
            If Not PushIdleFiltersToProbe(targetCtx) Then
                If Not StartSpaIdleProbe(targetCtx) Then GoTo ProbeUnavailable
            End If
        End If

        CaptureDiscoverySpaActivity = True
        Exit Function
    End If

    ' Full navigation destroys the page-world observer. Re-inject against the same browsing
    ' context. If the context itself disappeared, the error path clears targetCtx so the next
    ' recorder pump resolves the current main context instead.
    If StartSpaIdleProbe(targetCtx) Then
        CaptureDiscoverySpaActivity = True
        Exit Function
    End If

ProbeUnavailable:
    If Err.Number <> 0 Then
        If m_debugMode Then
            Debug.Print "BiDi Discovery: SPA probe unavailable: " & Err.Number & " " & Err.description
        End If
        Err.Clear
    End If
    targetCtx = vbNullString
    CaptureDiscoverySpaActivity = False
End Function

' Manual Discovery has different semantics from ProcessSpaProbeChangesForDiagnostics: this is a
' pure recorder sink. It MUST NOT record render evidence, touch carryover state or influence consensus
' merely because the user opened a manual recording window.
Private Sub ProcessDiscoverySpaProbeChanges(ByVal probe As Dictionary)
    On Error GoTo Done
    If Not m_isRecording Then Exit Sub
    If probe Is Nothing Then Exit Sub
    If Not probe.Exists("version") Then Exit Sub
    If CLng(probe("version")) <> SPA_PROBE_VERSION Then Exit Sub
    Dim changesObj As Object
    If Not TryGetObjectField(probe, "changes", changesObj) Then Exit Sub
    Dim changes As Collection
    Set changes = changesObj
    If changes.Count = 0 Then Exit Sub

    Dim v As Variant
    Dim logSummary As String
    For Each v In changes
        logSummary = logSummary & v & " "
    Next v
    logSummary = Trim$(logSummary)

    If Len(logSummary) > 500 Then logSummary = Left$(logSummary, 497) & "..."
    Dim dropped As Long, dropFirstTs As Double, dropLastTs As Double
    ReadProbeOverflow probe, dropped, dropFirstTs, dropLastTs
    logSummary = logSummary & ProbeChangeCountSuffix(changes.Count, dropped)
    If m_debugMode Then Debug.Print "[BiDi Discovery SPA Activity] " & logSummary

    Dim relTime As String
    relTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
    PushTimelineLine "[" & relTime & "] [SPA-ACT] " & logSummary

Done:
    Err.Clear
End Sub

Private Sub IncrementDispatchLossCounter(ByRef counter As Long)
    If counter < 2147483647 Then counter = counter + 1
End Sub

' The communicator owns transport/FIFO/parse loss. This records the distinct case where an
' event was parsed successfully but its upper-layer handler failed after FIFO consumption.
Private Sub RecordDispatchEventLoss(ByVal json As Object, ByRef detectedMethod As String)
    detectedMethod = vbNullString
    IncrementDispatchLossCounter m_dispatchEventLossCount

    If json Is Nothing Then
        IncrementDispatchLossCounter m_dispatchUnknownCriticalEventLossCount
        Exit Sub
    End If

    If TypeName(json) <> "Dictionary" Then
        IncrementDispatchLossCounter m_dispatchUnknownCriticalEventLossCount
        Exit Sub
    End If

    If Not TryGetScalarTextField(json, "method", detectedMethod) Then
        IncrementDispatchLossCounter m_dispatchUnknownCriticalEventLossCount
        Exit Sub
    End If
    If Len(detectedMethod) = 0 Then
        IncrementDispatchLossCounter m_dispatchUnknownCriticalEventLossCount
        Exit Sub
    End If

    Select Case detectedMethod
        Case "browsingContext.contextCreated", _
             "browsingContext.contextDestroyed", _
             "browsingContext.navigationStarted"
            IncrementDispatchLossCounter m_dispatchLifecycleEventLossCount

        Case "browsingContext.downloadWillBegin", _
             "browsingContext.downloadEnd"
            IncrementDispatchLossCounter m_dispatchDownloadEventLossCount

        Case "input.fileDialogOpened"
            IncrementDispatchLossCounter m_dispatchFileDialogEventLossCount
    End Select
End Sub

' Diagnostic only: writes where FIFO overflow happened relative to navigate and its settle
' phases. Changes no queue behaviour. overflowDelta is the eviction count since the previous
' mark, overflowTotal since recording started, depth the FIFO depth at this moment.
Private Sub NoteFifoPhase(ByVal phase As String)
    If Not m_isRecording Then Exit Sub
    If socket_ Is Nothing Then Exit Sub
    On Error GoTo Done

    Dim available As Boolean
    Dim nowOverflow As Long
    nowOverflow = SafeFifoOverflowCount(available)

    Dim depth As Long: depth = SafeEventQueueDepth()

    Dim line As String
    line = "[" & Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s] [FIFO-PHASE] phase=" & phase
    If available Then
        line = line & " | overflowDelta=" & CStr(NonNegativeDelta(nowOverflow, m_fifoPhaseLastOverflow)) & _
                      " | overflowTotal=" & CStr(NonNegativeDelta(nowOverflow, m_rqFifoOverflowBaseline))
        m_fifoPhaseLastOverflow = nowOverflow
    Else
        line = line & " | overflow=unavailable"
    End If
    PushTimelineLine line & " | depth=" & CStr(depth)
Done:
    Err.Clear
End Sub

' Diagnostic only: called after each recorder drain. Writes a line only when the communicator
' evicted events since the previous drain-level check, so it shows when (not why) overflow
' happened outside the navigate/settle marks, e.g. during manual recording.
Private Sub NoteFifoOverflowAfterDrain()
    Const MAX_DRAIN_LINES As Long = 40
    If Not m_isRecording Then Exit Sub
    If socket_ Is Nothing Then Exit Sub
    On Error GoTo Done

    Dim available As Boolean
    Dim nowOverflow As Long
    nowOverflow = SafeFifoOverflowCount(available)
    If Not available Then Exit Sub
    If nowOverflow <= m_fifoDrainLastOverflow Then Exit Sub

    Dim delta As Long: delta = nowOverflow - m_fifoDrainLastOverflow
    m_fifoDrainLastOverflow = nowOverflow
    If m_fifoDrainLinesWritten >= MAX_DRAIN_LINES Then
        m_fifoDrainLinesOmitted = m_fifoDrainLinesOmitted + 1
        Exit Sub
    End If
    m_fifoDrainLinesWritten = m_fifoDrainLinesWritten + 1

    Dim phase As String
    If m_discoveryManualPumpActive Then phase = "manual-drain" Else phase = "drain"
    PushTimelineLine "[" & Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & _
                     "s] [FIFO-PHASE] phase=" & phase & _
                     " | overflowDelta=" & CStr(delta) & _
                     " | overflowTotal=" & CStr(NonNegativeDelta(nowOverflow, m_rqFifoOverflowBaseline)) & _
                     " | depth=" & CStr(SafeEventQueueDepth())
Done:
    Err.Clear
End Sub

' Raises the communicator FIFO caps while recording; restored by RestoreRecorderFifoCap.
Private Sub RaiseRecorderFifoCap()
    m_recorderFifoCapText = "unavailable"
    m_recorderFifoBytesText = "unavailable"
    If socket_ Is Nothing Then Exit Sub
    On Error Resume Next

    ' Only raise: a cap already at or above the recorder cap is left untouched (and not restored).
    Dim prevCap As Long
    If Not m_recorderFifoCapRaised Then
        prevCap = socket_.EventBufferMaxCount
        If Err.Number = 0 Then
            If prevCap < RECORDER_FIFO_COUNT_CAP Then
                socket_.EventBufferMaxCount = RECORDER_FIFO_COUNT_CAP
                If Err.Number = 0 Then
                    m_recorderFifoCapPrev = prevCap
                    m_recorderFifoCapRaised = True
                End If
            End If
        End If
        Err.Clear
    End If
    m_recorderFifoCapText = CStr(socket_.EventBufferMaxCount)
    If Err.Number <> 0 Then m_recorderFifoCapText = "unavailable"
    Err.Clear

    Dim prevBytes As Long
    If Not m_recorderFifoBytesRaised Then
        prevBytes = socket_.EventBufferMaxBytes
        If Err.Number = 0 Then
            If prevBytes < RECORDER_FIFO_BYTE_CAP Then
                socket_.EventBufferMaxBytes = RECORDER_FIFO_BYTE_CAP
                If Err.Number = 0 Then
                    m_recorderFifoBytesPrev = prevBytes
                    m_recorderFifoBytesRaised = True
                End If
            End If
        End If
        Err.Clear
    End If
    m_recorderFifoBytesText = CStr(socket_.EventBufferMaxBytes)
    If Err.Number <> 0 Then m_recorderFifoBytesText = "unavailable"
    Err.Clear

    socket_.ResetEventBufferPeak
    Err.Clear
End Sub

Private Function SafeFifoByBytesCount(ByRef available As Boolean) As Long
    available = False
    On Error GoTo Unavailable
    SafeFifoByBytesCount = socket_.FifoOverflowByBytesCount
    available = True
    Exit Function
Unavailable:
    Err.Clear
End Function

Private Function RecorderFifoPeakText() As String
    On Error GoTo Unavailable
    RecorderFifoPeakText = CStr(socket_.MaxEventBufferBytes)
    Exit Function
Unavailable:
    RecorderFifoPeakText = "unavailable"
    Err.Clear
End Function

Private Function SafeEventBufferBytes() As Long
    On Error GoTo Unavailable
    SafeEventBufferBytes = socket_.EventBufferBytes
    Exit Function
Unavailable:
    SafeEventBufferBytes = 0
    Err.Clear
End Function

' drainFirst: dispatch the backlog down below the previous cap first, so lowering the cap does
' not evict buffered events on the next enqueue. Teardown paths restore without draining.
Private Sub RestoreRecorderFifoCap(ByVal drainFirst As Boolean)
    If Not m_recorderFifoCapRaised And Not m_recorderFifoBytesRaised Then Exit Sub
    Dim countRaised As Boolean: countRaised = m_recorderFifoCapRaised
    Dim bytesRaised As Boolean: bytesRaised = m_recorderFifoBytesRaised
    m_recorderFifoCapRaised = False
    m_recorderFifoBytesRaised = False
    If socket_ Is Nothing Then Exit Sub
    On Error Resume Next
    If drainFirst Then
        Dim pass As Long
        Dim fits As Boolean
        For pass = 1 To 60
            fits = True
            If countRaised Then fits = (SafeEventQueueDepth() < m_recorderFifoCapPrev)
            If fits And bytesRaised Then fits = (SafeEventBufferBytes() < m_recorderFifoBytesPrev)
            If fits Then Exit For
            ProcessRecorderQueueCore False
        Next pass
    End If
    If countRaised Then socket_.EventBufferMaxCount = m_recorderFifoCapPrev
    If bytesRaised Then socket_.EventBufferMaxBytes = m_recorderFifoBytesPrev
    If m_debugMode Then
        Debug.Print "BiDi: recorder FIFO caps restored | EventBufferMaxCount=" & _
                    CStr(socket_.EventBufferMaxCount) & _
                    " | EventBufferMaxBytes=" & CStr(socket_.EventBufferMaxBytes) & _
                    " | depth=" & CStr(SafeEventQueueDepth())
    End If
    Err.Clear
End Sub

Private Sub ResetRecorderQueueStats()
    m_rqEvents = 0: m_rqDrains = 0: m_rqParsed = 0: m_rqFast = 0: m_rqFastMs = 0#
    m_rqParseMs = 0#
    m_rqReduced = 0: m_rqReducedFallback = 0
    m_rqMaxLagMs = 0#: m_rqMaxLagArrivalSec = 0#
    m_rqLagOver1s = 0: m_rqLagOver5s = 0
    m_rqMaxDepth = 0
    m_discoveryNavPauseCount = 0: m_discoveryNavPauseTimeouts = 0: m_discoveryPollQueryFailures = 0
    m_discoveryPromptPauseCount = 0
    m_rqMaxDrainGapMs = 0#: m_rqMaxDrainGapEndSec = 0#: m_rqLastDrainEndMs = 0#
    m_rqLossBaseline = CurrentTotalAsyncEventLossCount()
    m_rqOversizeBaseline = SafeTransportOversizedEventCount()
    Dim fifoBaselineAvailable As Boolean
    m_rqFifoOverflowBaseline = SafeFifoOverflowCount(fifoBaselineAvailable)
    m_rqFifoByBytesBaseline = SafeFifoByBytesCount(fifoBaselineAvailable)
    m_fifoPhaseLastOverflow = m_rqFifoOverflowBaseline
    m_fifoPhaseSettleMarked = False
    m_fifoDrainLastOverflow = m_rqFifoOverflowBaseline
    m_fifoDrainLinesWritten = 0
    m_fifoDrainLinesOmitted = 0
    m_rqParsedOversizeBaseline = SafeParsedOversizeCount()
    m_rqMalformedBaseline = SafeParsedMalformedCount()
    m_rqDispatchBaseline = m_dispatchEventLossCount
    m_rqCriticalBaseline = SafeCriticalEventLossCount()
    m_rqLossCauseShown = False
End Sub

Private Function SafeParsedOversizeCount() As Long
    On Error GoTo Unavailable
    SafeParsedOversizeCount = socket_.DroppedParsedOversizeCount
    Exit Function
Unavailable:
    SafeParsedOversizeCount = 0
End Function

Private Function SafeParsedMalformedCount() As Long
    On Error GoTo Unavailable
    SafeParsedMalformedCount = socket_.DroppedParsedMalformedCount
    Exit Function
Unavailable:
    SafeParsedMalformedCount = 0
End Function

' Losses of events the wrapper depends on: context lifecycle, navigationStarted, download,
' file dialog, and events whose method could not be read (communicator and dispatch).
Private Function SafeCriticalEventLossCount() As Long
    Dim total As Double
    total = CDbl(m_dispatchLifecycleEventLossCount) + CDbl(m_dispatchDownloadEventLossCount) + _
            CDbl(m_dispatchFileDialogEventLossCount) + CDbl(m_dispatchUnknownCriticalEventLossCount)

    On Error GoTo Done
    If Not socket_ Is Nothing Then
        total = total + CDbl(socket_.LifecycleEventLossCount) + CDbl(socket_.DownloadEventLossCount) + _
                CDbl(socket_.FileDialogEventLossCount) + CDbl(socket_.UnknownCriticalEventLossCount)
    End If
Done:
    If total >= 2147483647# Then
        SafeCriticalEventLossCount = 2147483647
    Else
        SafeCriticalEventLossCount = CLng(total)
    End If
End Function

Private Function NonNegativeDelta(ByVal current As Long, ByVal baseline As Long) As Long
    If current > baseline Then NonNegativeDelta = current - baseline
End Function

' FIFO-overflow event drops; already included in the total async loss count.
Private Function SafeFifoOverflowCount(ByRef available As Boolean) As Long
    available = False
    On Error GoTo Unavailable
    SafeFifoOverflowCount = socket_.FifoOverflowEventCount
    available = True
    Exit Function
Unavailable:
    SafeFifoOverflowCount = 0
    Err.Clear
End Function

Private Function SafeTransportOversizedEventCount() As Long
    On Error GoTo Unavailable
    SafeTransportOversizedEventCount = socket_.TransportOversizedEventCount
    Exit Function
Unavailable:
    SafeTransportOversizedEventCount = 0
End Function

Private Function SafeEventQueueDepth() As Long
    On Error GoTo Unavailable
    SafeEventQueueDepth = socket_.EventQueueDepth
    Exit Function
Unavailable:
    SafeEventQueueDepth = -1
End Function

Private Sub NoteRecorderDrainStart(ByVal startMs As Double)
    m_rqDrains = m_rqDrains + 1
    If m_rqLastDrainEndMs > 0 Then
        If startMs - m_rqLastDrainEndMs > m_rqMaxDrainGapMs Then
            m_rqMaxDrainGapMs = startMs - m_rqLastDrainEndMs
            m_rqMaxDrainGapEndSec = (startMs / 1000#) - m_recorderStartTime
        End If
    End If
    Dim depth As Long: depth = SafeEventQueueDepth()
    If depth > m_rqMaxDepth Then m_rqMaxDepth = depth
End Sub

Private Sub NoteRecorderEventTaken(ByVal callStartMs As Double, ByVal arrivalMs As Double, _
                                   ByVal handledFast As Boolean, ByVal parsedOk As Boolean)
    Dim nowValue As Double: nowValue = socket_.nowMs()
    m_rqEvents = m_rqEvents + 1
    If handledFast Then m_rqFast = m_rqFast + 1
    If parsedOk Then m_rqParsed = m_rqParsed + 1
    If nowValue >= callStartMs Then
        If handledFast Then
            m_rqFastMs = m_rqFastMs + (nowValue - callStartMs)
        ElseIf parsedOk Then
            m_rqParseMs = m_rqParseMs + (nowValue - callStartMs)
        End If
    End If
    If arrivalMs <= 0# Then Exit Sub
    Dim lagMs As Double: lagMs = nowValue - arrivalMs
    If lagMs > 1000# Then m_rqLagOver1s = m_rqLagOver1s + 1
    If lagMs > 5000# Then m_rqLagOver5s = m_rqLagOver5s + 1
    If lagMs > m_rqMaxLagMs Then
        m_rqMaxLagMs = lagMs
        m_rqMaxLagArrivalSec = (arrivalMs / 1000#) - m_recorderStartTime
    End If
End Sub

Private Sub AppendRecorderQueueStats()
    Dim lossDelta As Long
    lossDelta = CurrentTotalAsyncEventLossCount() - m_rqLossBaseline
    If lossDelta < 0 Then lossDelta = 0
    Dim lossText As String: lossText = CStr(lossDelta)
    If lossDelta > 0 Then
        Dim oversizeDelta As Long
        oversizeDelta = SafeTransportOversizedEventCount() - m_rqOversizeBaseline
        If oversizeDelta < 0 Then oversizeDelta = 0
        lossText = lossText & " (transportOversize=" & CStr(oversizeDelta)

        Dim fifoAvailable As Boolean
        Dim fifoNow As Long
        fifoNow = SafeFifoOverflowCount(fifoAvailable)
        If fifoAvailable Then
            lossText = lossText & ", fifoOverflow=" & CStr(NonNegativeDelta(fifoNow, m_rqFifoOverflowBaseline))
            Dim byBytesAvailable As Boolean
            Dim byBytesNow As Long
            byBytesNow = SafeFifoByBytesCount(byBytesAvailable)
            If byBytesAvailable Then _
                lossText = lossText & " (byBytes=" & CStr(NonNegativeDelta(byBytesNow, m_rqFifoByBytesBaseline)) & ")"
        Else
            lossText = lossText & ", fifoOverflow=unavailable"
        End If

        Dim causeDelta As Long
        causeDelta = NonNegativeDelta(SafeParsedOversizeCount(), m_rqParsedOversizeBaseline)
        If causeDelta > 0 Then lossText = lossText & ", parsedOversize=" & CStr(causeDelta)
        causeDelta = NonNegativeDelta(SafeParsedMalformedCount(), m_rqMalformedBaseline)
        If causeDelta > 0 Then lossText = lossText & ", malformed=" & CStr(causeDelta)
        causeDelta = NonNegativeDelta(m_dispatchEventLossCount, m_rqDispatchBaseline)
        If causeDelta > 0 Then lossText = lossText & ", dispatch=" & CStr(causeDelta)

        lossText = lossText & ", critical=" & _
                   CStr(NonNegativeDelta(SafeCriticalEventLossCount(), m_rqCriticalBaseline)) & ")"
        m_rqLossCauseShown = True
    End If

    Dim avgParseUs As Double, avgFastUs As Double
    If m_rqParsed > 0 Then avgParseUs = m_rqParseMs * 1000# / m_rqParsed
    If m_rqFast > 0 Then avgFastUs = m_rqFastMs * 1000# / m_rqFast

    PushTimelineLine "[end] [RECORDER-QUEUE-STATS] events=" & CStr(m_rqEvents) & _
                     " | parsed=" & CStr(m_rqParsed) & " | fastPath=" & CStr(m_rqFast) & _
                     " | reducedEvents=" & CStr(m_rqReduced) & " | fallbackOriginalParse=" & CStr(m_rqReducedFallback) & _
                     " | drains=" & CStr(m_rqDrains) & _
                     " | maxEventFifoDepth=" & CStr(m_rqMaxDepth) & _
                     " | fifoCap=" & m_recorderFifoCapText & _
                     " | fifoByteCap=" & m_recorderFifoBytesText & _
                     " | maxFifoBytes=" & RecorderFifoPeakText() & _
                     " | maxDispatchLagMs=" & Format$(m_rqMaxLagMs, "0") & _
                     " | maxLagArrivalAt=" & Format$(m_rqMaxLagArrivalSec, "0.00") & "s" & _
                     " | lagOver1s=" & CStr(m_rqLagOver1s) & " | lagOver5s=" & CStr(m_rqLagOver5s) & _
                     " | maxDrainGapMs=" & Format$(m_rqMaxDrainGapMs, "0") & _
                     " | maxDrainGapEndAt=" & Format$(m_rqMaxDrainGapEndSec, "0.00") & "s" & _
                     " | parseMs=" & Format$(m_rqParseMs, "0") & " | avgParseUs=" & Format$(avgParseUs, "0") & _
                     " | fastPathMs=" & Format$(m_rqFastMs, "0") & " | avgFastPathUs=" & Format$(avgFastUs, "0") & _
                     " | asyncLossSinceStart=" & lossText & _
                     " | navPollPauses=" & CStr(m_discoveryNavPauseCount) & _
                     " | navPauseTimeouts=" & CStr(m_discoveryNavPauseTimeouts) & _
                     " | pollQueryFailures=" & CStr(m_discoveryPollQueryFailures) & _
                     IIf(m_discoveryPromptPauseCount > 0, " | promptPollPauses=" & CStr(m_discoveryPromptPauseCount), "")
End Sub


Private Sub ProcessRecorderQueueCore(ByVal nonBlocking As Boolean, _
                                     Optional ByVal skipFairnessCountCap As Boolean = False, _
                                     Optional ByVal budgetMs As Long = 0)
    If m_isProcessingQueue Then Exit Sub
    ' budgetMs > 0 replaces the non-blocking 250ms budget (used for the idle part of the
    ' URL-stability heartbeat); it is checked after each event, like the default budget.
    Dim drainBudgetMs As Long: drainBudgetMs = NONBLOCKING_DRAIN_BUDGET_MS
    If budgetMs > 0 Then drainBudgetMs = budgetMs

    m_isProcessingQueue = True
    Dim json As Object
    Dim processedCount As Long
    Dim consecutiveErrors As Long
    Dim droppedCount As Long
    Dim dropLogCount As Long
    Dim batchStartMs As Double
    Const MAX_MESSAGES_PER_BATCH As Long = 1000
    Const MAX_DROP_LOGS_PER_BATCH As Long = 5

    batchStartMs = socket_.nowMs()
    Dim rqTrack As Boolean: rqTrack = m_isRecording
    If rqTrack Then NoteRecorderDrainStart batchStartMs
    On Error GoTo cleanup

    Do While processedCount < MAX_MESSAGES_PER_BATCH
        Set json = Nothing

        Dim dropReason As String
        Dim messageConsumed As Boolean
        Dim rawMsg As String
        Dim arrivalMs As Double
        Dim probeMethod As String, probeReqId As String, probeUrl As String
        Dim probeRedirect As Long
        Dim handledFast As Boolean
        Dim rqT0 As Double
        messageConsumed = socket_.TryGetEventText( _
                              rawMsg, dropReason, arrivalMs, MIN_MSG_SIZE, _
                              socket_.ParsedAsyncEventMaxChars, nonBlocking)
        If Not messageConsumed Then Exit Do
        rqT0 = socket_.nowMs()

        handledFast = False
        If Len(rawMsg) > 0 Then
            handledFast = TryExtractRecorderScriptFastFields(rawMsg, probeMethod, probeReqId, probeUrl, probeRedirect)
            If Not handledFast Then
                Dim reducedMsg As String
                Dim parsedReduced As Boolean
                parsedReduced = False

                If TryBuildReducedRecorderEvent(rawMsg, reducedMsg) Then
                    parsedReduced = TryParseReducedJson(reducedMsg, json)
                    reducedMsg = vbNullString
                    If rqTrack Then
                        If parsedReduced Then m_rqReduced = m_rqReduced + 1 Else m_rqReducedFallback = m_rqReducedFallback + 1
                    End If
                End If

                If Not parsedReduced Then
                    Call socket_.ParseEventText(rawMsg, json, dropReason)
                End If
            End If
        End If

        ' Count valid and dropped messages alike so malformed traffic cannot bypass the batch cap.
        processedCount = processedCount + 1
        If rqTrack Then NoteRecorderEventTaken rqT0, arrivalMs, handledFast, Not (json Is Nothing)

        If handledFast Then
            On Error Resume Next
            ApplyRecorderScriptFastPath probeMethod, probeReqId, probeUrl, probeRedirect
            If Err.Number <> 0 Then
                IncrementDispatchLossCounter m_dispatchEventLossCount
                If m_debugMode Then Debug.Print "BiDi: Fast-path error | method=" & probeMethod & _
                                                " | Err " & CStr(Err.Number) & ": " & Err.description
                Err.Clear
            End If
            On Error GoTo cleanup
            consecutiveErrors = 0
        ElseIf json Is Nothing Then
            droppedCount = droppedCount + 1
            If m_debugMode And dropLogCount < MAX_DROP_LOGS_PER_BATCH Then
                Debug.Print "BiDi: Dropped recorder event: " & dropReason
                dropLogCount = dropLogCount + 1
            End If
        Else
            On Error Resume Next
            DispatchGlobalEvents json, rawMsg

            Dim dispatchErrNum As Long
            Dim dispatchErrDesc As String
            dispatchErrNum = Err.Number
            dispatchErrDesc = Err.description
            Err.Clear

            If dispatchErrNum <> 0 Then
                Dim dispatchMethod As String
                RecordDispatchEventLoss json, dispatchMethod

                consecutiveErrors = consecutiveErrors + 1
                If m_debugMode Then
                    Debug.Print "BiDi: Dispatch error #" & consecutiveErrors & _
                                " | method=" & IIf(Len(dispatchMethod) > 0, dispatchMethod, "(unknown)") & _
                                " | Err " & CStr(dispatchErrNum) & ": " & dispatchErrDesc
                End If
            Else
                consecutiveErrors = 0
            End If
            On Error GoTo cleanup

            If consecutiveErrors >= 10 Then
                Debug.Print "BiDi Critical: 10 consecutive dispatch errors. Abandoning queue."
                Exit Do
            End If
        End If

        If nonBlocking Then
            If Not skipFairnessCountCap Then
                If processedCount >= NONBLOCKING_DRAIN_MAX_MESSAGES Then Exit Do
            End If
            If (socket_.nowMs() - batchStartMs) >= drainBudgetMs Then Exit Do
        Else
            If (processedCount Mod 100) = 0 Then socket_.PumpMessages 100
        End If
    Loop

    If m_debugMode And droppedCount > dropLogCount Then
        Debug.Print "BiDi: " & (droppedCount - dropLogCount) & _
                    " additional recorder event drop(s) suppressed in this batch."
    End If

cleanup:
    If rqTrack Then m_rqLastDrainEndMs = socket_.nowMs()
    m_isProcessingQueue = False

    If Err.Number <> 0 Then
        Debug.Print "BiDi Critical Error in ProcessRecorderQueueCore: " & Err.description
    End If
End Sub


Private Sub CacheRecorderRequest(ByVal requestId As String, ByVal rawUrl As String)
    If Len(requestId) = 0 Then Exit Sub
    If m_recRequestUrlById Is Nothing Then Set m_recRequestUrlById = New Dictionary
    If m_recRequestKeyById Is Nothing Then Set m_recRequestKeyById = New Dictionary

    m_recRequestUrlById(requestId) = rawUrl
    m_recRequestKeyById(requestId) = NormalizeEndpointKey(rawUrl)
End Sub

Private Function TryGetCachedRecorderRequest(ByVal requestId As String, _
                                             ByRef rawUrl As String, _
                                             ByRef normalizedKey As String) As Boolean
    If Len(requestId) = 0 Then Exit Function

    If Not m_recRequestUrlById Is Nothing Then
        If m_recRequestUrlById.Exists(requestId) Then rawUrl = CStr(m_recRequestUrlById(requestId))
    End If
    If Not m_recRequestKeyById Is Nothing Then
        If m_recRequestKeyById.Exists(requestId) Then normalizedKey = CStr(m_recRequestKeyById(requestId))
    End If

    TryGetCachedRecorderRequest = (Len(rawUrl) > 0 Or Len(normalizedKey) > 0)
End Function

' JSON field access policy (keep these three categories distinct):
'   TryGet...Field   : optional field. Missing/Null/wrong kind -> False, caller decides.
'   Require...       : mandatory field. Missing/Null/Object/empty -> raise with (path: state).
'   Direct CStr(...) : intentionally left where an invalid type MUST raise and flow into
'                      the existing error/event-loss path. Do not convert these to TryGet;
'                      doing so silently turns a detected protocol violation into a skip.
Private Function TryGetObjectField(ByVal source As Object, _
                                   ByVal key As String, _
                                   ByRef Value As Object) As Boolean
    Set Value = Nothing
    If source Is Nothing Then Exit Function
    If Not source.Exists(key) Then Exit Function
    If Not IsObject(source(key)) Then Exit Function

    Dim candidate As Object
    Set candidate = source(key)
    If candidate Is Nothing Then Exit Function

    Set Value = candidate
    TryGetObjectField = True
End Function

Private Function TryGetScalarTextField(ByVal source As Object, _
                                   ByVal key As String, _
                                   ByRef Value As String) As Boolean
    ' Accepts any non-Null, non-object scalar that CStr can represent.
    ' This is intentionally not a strict vbString validator.
    Value = vbNullString
    If source Is Nothing Then Exit Function
    If Not source.Exists(key) Then Exit Function

    Dim v As Variant
    Assign v, source(key)
    If IsObject(v) Or IsNull(v) Or IsEmpty(v) Or IsError(v) Then Exit Function

    Value = CStr(v)
    TryGetScalarTextField = True
End Function

Private Function EventArrivalSuffix() As String
    If Not m_isRecording Then Exit Function
    Dim arrivalMs As Double
    arrivalMs = socket_.LastEventArrivalMs
    If arrivalMs <= 0 Then Exit Function
    EventArrivalSuffix = " | at=" & Format$((arrivalMs / 1000#) - m_recorderStartTime, "0.00") & "s"
End Function


' Marks network lines outside the recorder top-level context. Unmarked = recorder context,
' or any non-empty context when the recorder context could not be resolved.
Private Function RecorderContextSuffix(ByVal params As Object) As String
    Dim c As String
    Call TryGetScalarTextField(params, "context", c)
    If Len(c) = 0 Then
        RecorderContextSuffix = " | ctx=(empty)"
    ElseIf Len(m_recorderTopContextId) > 0 Then
        If StrComp(c, m_recorderTopContextId, vbBinaryCompare) <> 0 Then _
            RecorderContextSuffix = " | ctx=other:" & Left$(c, 8)
    End If
End Function

Private Function EventArrivalRelSec() As Double
    Dim arrivalMs As Double
    arrivalMs = socket_.LastEventArrivalMs
    If arrivalMs > 0 Then
        EventArrivalRelSec = (arrivalMs / 1000#) - m_recorderStartTime
    Else
        EventArrivalRelSec = (socket_.nowMs() / 1000#) - m_recorderStartTime
    End If
End Function
Private Sub FormatAndStoreLog(ByVal json As Object, Optional ByRef rawText As String = vbNullString)
    ' Guard keys explicitly; blanket OERN would hide malformed event structures.

    Dim method As String
    If Not TryGetScalarTextField(json, "method", method) Then Exit Sub

    Select Case method
        Case "network.responseCompleted", "network.fetchError", "browsingContext.load", "browsingContext.domContentLoaded", "log.entryAdded", "network.beforeRequestSent"
        Case Else
            Exit Sub
    End Select

    Dim params As Object
    Dim LogLine As String
    Dim relTime As String

    If Not TryGetObjectField(json, "params", params) Then Exit Sub

    relTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"

    Select Case method
        Case "network.responseCompleted"
            Dim res As Object
            If Not TryGetObjectField(params, "response", res) Then Exit Sub
            Dim resUrl As String
            Dim mime As String
            If Not TryGetScalarTextField(res, "url", resUrl) Then Exit Sub
            If Not TryGetScalarTextField(res, "mimeType", mime) Then Exit Sub
            Dim resKey As String: resKey = NormalizeEndpointKey(resUrl)
            Dim resId As String: resId = ""
            Dim resReq As Object
            If TryGetObjectField(params, "request", resReq) Then _
                Call TryGetScalarTextField(resReq, "request", resId)
            TrackRecorderRequestHopTerminal params, resId

            Dim resSuppressed As Boolean
            resSuppressed = IsRecorderSuppressedUrl(resUrl)
            If Not resSuppressed And m_excludeResources Then resSuppressed = IsNoiseMime(mime)
            If resSuppressed Then
                BumpSuppressed resKey, IIf(IsIdleIgnored(resUrl), "skip", "track")
                Exit Sub
            End If

            Dim resStatus As String: resStatus = ""
            Call TryGetScalarTextField(res, "status", resStatus)
            LogLine = "[" & relTime & "] [RES] " & resStatus & " [" & mime & "] | id=" & ShortId(resId) & _
                      " | key=" & resKey & " | idle=" & IIf(IsIdleIgnored(resUrl), "skip", "track") & _
                      RecorderContextSuffix(params)

            ' Never call network.getData from event dispatch. Only classify/store the full request id;
            ' actual synchronous pulls happen later after recording is stopped (or a future safe point).
            If m_bodyCaptureActive Then
                ConsiderResponseBodyCandidate params, res, mime, resUrl, resId, resStatus, rawText
            End If

            ' Only tracked API responses arriving during an active wait enter this wait's
            ' render-evidence check (completion interval taken at dispatch).
            If m_isRecording And m_waitStackDepth > 0 And Not IsIdleIgnored(resUrl) Then
                If InStr(1, LCase$(mime), "json") > 0 Then
                    Dim resCtx As String
                    resCtx = GetPathString(json, "params.context")
                    If Len(m_renderEvidenceContextId) > 0 And _
                       StrComp(resCtx, m_renderEvidenceContextId, vbBinaryCompare) = 0 Then
                        RecordWaitJson json, resKey
                    End If
                End If
            End If

        Case "network.beforeRequestSent"
            Dim reqObj As Object
            If Not TryGetObjectField(params, "request", reqObj) Then Exit Sub
            Dim reqUrl As String
            If Not TryGetScalarTextField(reqObj, "url", reqUrl) Then Exit Sub
            Dim reqId As String: reqId = ""
            Call TryGetScalarTextField(reqObj, "request", reqId)
            TrackRecorderRequestHopStart params, reqId

            ' Cache correlation before output suppression. fetchError may omit/replace URL even when
            ' beforeRequestSent already supplied it, and suppressed resources still need ERR pairing.
            CacheRecorderRequest reqId, reqUrl

            If IsRecorderSuppressedUrl(reqUrl) Then BumpSuppressed NormalizeEndpointKey(reqUrl), IIf(IsIdleIgnored(reqUrl), "skip", "track"): Exit Sub
            Dim reqMethod As String: reqMethod = ""
            Call TryGetScalarTextField(reqObj, "method", reqMethod)
            LogLine = "[" & relTime & "] [REQ] " & reqMethod & " | id=" & ShortId(reqId) & _
                      " | key=" & NormalizeEndpointKey(reqUrl) & _
                      " | idle=" & IIf(IsIdleIgnored(reqUrl), "skip", "track") & _
                      RecorderContextSuffix(params)

            ' Request bodies are only classified here; the synchronous network.getData pull is
            ' deferred until Stop (or a future explicitly safe recovery point).
            If m_requestBodyCaptureActive Then
                ConsiderRequestBodyCandidate params, reqObj, reqUrl, reqId, reqMethod, rawText
            End If

        Case "network.fetchError"
            ' Log blocker matches as [BLOCK] and all other fetch failures as [ERR]. Chromium can
            ' omit the URL here, so fall back to the beforeRequestSent correlation cache.
            Dim ferReq As Object
            If Not TryGetObjectField(params, "request", ferReq) Then Exit Sub

            Dim ferId As String: ferId = ""
            Call TryGetScalarTextField(ferReq, "request", ferId)
            TrackRecorderRequestHopTerminal params, ferId

            Dim ferUrl As String
            Call TryGetScalarTextField(ferReq, "url", ferUrl)
            Dim ferKey As String
            If Len(ferUrl) > 0 And StrComp(ferUrl, "UNKNOWN", vbTextCompare) <> 0 Then
                ferKey = NormalizeEndpointKey(ferUrl)
            Else
                ferUrl = vbNullString
                Call TryGetCachedRecorderRequest(ferId, ferUrl, ferKey)
            End If
            If Len(ferKey) = 0 Then ferKey = "UNKNOWN"

            If Len(ferUrl) > 0 Then
                If IsRecorderSuppressedUrl(ferUrl) Then BumpSuppressed ferKey, IIf(IsIdleIgnored(ferUrl), "skip", "track"): Exit Sub
            End If

            Dim wasBlocked As Boolean: wasBlocked = False
            If m_blockingPatterns.Count > 0 And Len(ferUrl) > 0 Then
                Dim ferTok As Variant
                For Each ferTok In m_blockingPatterns
                    If UrlMatchesPattern(ferUrl, CStr(ferTok)) Then
                        wasBlocked = True
                        Exit For
                    End If
                Next
            End If

            Dim ferIdle As String
            ferIdle = "track"
            If Len(ferUrl) > 0 Then
                If IsIdleIgnored(ferUrl) Then ferIdle = "skip"
            End If

            If wasBlocked Then
                LogLine = "[" & relTime & "] [BLOCK] | id=" & ShortId(ferId) & _
                          " | key=" & ferKey & _
                          " | idle=" & ferIdle & _
                          RecorderContextSuffix(params)
            Else
                Dim ferErr As String: ferErr = ""
                Call TryGetScalarTextField(params, "errorText", ferErr)
                If Len(ferErr) = 0 Then ferErr = "(empty)"
                LogLine = "[" & relTime & "] [ERR] " & ferErr & _
                          " | id=" & ShortId(ferId) & _
                          " | key=" & ferKey & _
                          " | idle=" & ferIdle & _
                          RecorderContextSuffix(params)
            End If

        Case "browsingContext.load", "browsingContext.domContentLoaded"
            ReleaseDiscoveryNavPause GetPathString(json, "params.context")
            Dim navUrl As String
            If Not TryGetScalarTextField(params, "url", navUrl) Then Exit Sub
            If method = "browsingContext.domContentLoaded" Then
                If StrComp(GetPathString(json, "params.context"), DiscoveryNavPauseTargetContext(), vbBinaryCompare) = 0 Then _
                    m_discoveryNavPauseDocUrl = navUrl
            End If
            ' Normalize navigation URLs so opaque authentication payloads cannot bloat the log.
            ' An initial about:blank document can report an empty URL (seen on a cross-origin iframe).
            Dim navShown As String: navShown = NormalizeNavigationDetail(navUrl)
            If Len(navShown) = 0 Then navShown = "(empty-url)"
            LogLine = "[" & relTime & "] [NAV] " & Replace(method, "browsingContext.", "") & " - " & navShown & RecorderContextSuffix(params)

            ' Only a document load in the current render-evidence context invalidates that
            ' evidence/carryover state; unrelated iframe/tab loads must not erase this wait.
            Dim navCtx As String
            navCtx = GetPathString(json, "params.context")
            If m_capturePopupActions And method = "browsingContext.domContentLoaded" Then _
                NotePopupDocumentLoaded navCtx
            If method = "browsingContext.domContentLoaded" And m_isRecording And m_captureUserActions Then
                ' On ordinary navigation the new realm emits READY; a document.open/write
                ' refresh can emit a second DCL without a new READY and erase listeners.
                If Len(navCtx) > 0 And Not m_userActionReadyRealmByContext Is Nothing Then
                    If m_userActionReadyRealmByContext.Exists(navCtx) Then
                        Dim readyRealmForDcl As String
                        readyRealmForDcl = CStr(m_userActionReadyRealmByContext(navCtx))
                        If Not m_userActionLastDclRealmByContext Is Nothing Then
                            ' First DCL in a new READY realm supplies a stable navigation URL.
                            ' Same-realm document.write DCL must NOT overwrite this locator hint.
                            Dim newDocumentForContext As Boolean
                            newDocumentForContext = True
                            If m_userActionLastDclRealmByContext.Exists(navCtx) Then
                                newDocumentForContext = _
                                    (StrComp(CStr(m_userActionLastDclRealmByContext(navCtx)), _
                                             readyRealmForDcl, vbBinaryCompare) <> 0)
                            End If
                            If newDocumentForContext Then
                                If Not m_userActionContextUrlByContext Is Nothing Then _
                                    m_userActionContextUrlByContext(navCtx) = _
                                        NormalizeNavigationDetail(navUrl)
                                If Not m_userActionCtxUrlByRealm Is Nothing Then _
                                    m_userActionCtxUrlByRealm(readyRealmForDcl) = NormalizeNavigationDetail(navUrl)
                            End If
                            If m_userActionLastDclRealmByContext.Exists(navCtx) Then
                                If StrComp(CStr(m_userActionLastDclRealmByContext(navCtx)), _
                                           readyRealmForDcl, vbBinaryCompare) = 0 Then
                                    If Not m_userActionPendingRebind Is Nothing Then _
                                        m_userActionPendingRebind(navCtx) = socket_.nowMs()
                                End If
                            End If
                            m_userActionLastDclRealmByContext(navCtx) = readyRealmForDcl
                        End If
                    End If
                End If
                If Len(navCtx) > 0 And Not m_userActionContextUrlByContext Is Nothing Then
                    If Not m_userActionContextUrlByContext.Exists(navCtx) Then _
                        m_userActionContextUrlByContext(navCtx) = NormalizeNavigationDetail(navUrl)
                End If
            End If
            If Len(m_renderEvidenceContextId) > 0 And _
               StrComp(navCtx, m_renderEvidenceContextId, vbBinaryCompare) = 0 Then
                Set m_waitJsonRecords = Nothing
                m_hasCarryoverHintForNextWait = False
                m_carryoverContextId = vbNullString
                m_carryoverNoteArmedThisWait = False
                m_carryoverNoteEmittedThisWait = False
            End If

        Case "log.entryAdded"
            Dim logLevel As String
            If Not TryGetScalarTextField(params, "level", logLevel) Then Exit Sub
            If logLevel = "error" Then
                Dim logText As String: logText = ""
                Call TryGetScalarTextField(params, "text", logText)
                If Len(logText) > MAX_CONSOLE_LOG_TEXT_SIZE Then _
                    logText = Left$(logText, MAX_CONSOLE_LOG_TEXT_SIZE) & "...(truncated)"
                LogLine = "[" & relTime & "] [CONSOLE-ERR] " & logText
            End If
    End Select

    If LogLine <> "" Then PushTimelineLine LogLine & EventArrivalSuffix()
End Sub

' PushTimelineLine is the sole timeline-line append point and accounts for evicted head lines.
' lines.
Private Sub PushTimelineLine(ByVal s As String)
    If m_recorderLogs Is Nothing Then Exit Sub
    If m_recorderLogs.Count >= MAX_LOG_SIZE Then
        m_recorderLogs.Remove 1
        m_droppedHeadCount = m_droppedHeadCount + 1
    End If
    m_recorderLogs.Add s
End Sub

' Shared pattern semantics follow the Discovery Log contract: no '*' means a
' case-insensitive substring; '*' is the only wildcard and all other characters are literal.
Private Function UrlMatchesPattern(ByVal Url As String, ByVal pat As String) As Boolean
    If Len(pat) = 0 Then Exit Function

    Dim u As String: u = LCase$(Url)
    Dim p As String: p = LCase$(pat)
    If InStr(p, "*") = 0 Then
        UrlMatchesPattern = (InStr(1, u, p, vbBinaryCompare) > 0)
        Exit Function
    End If

    Dim parts() As String: parts = Split(p, "*")
    Dim searchPos As Long: searchPos = 1
    Dim i As Long
    Dim token As String
    Dim foundAt As Long

    For i = LBound(parts) To UBound(parts)
        token = parts(i)
        If Len(token) > 0 Then
            foundAt = InStr(searchPos, u, token, vbBinaryCompare)
            If foundAt = 0 Then Exit Function
            searchPos = foundAt + Len(token)
        End If
    Next i

    UrlMatchesPattern = True
End Function

Private Function IsRecorderSuppressedUrl(ByVal Url As String) As Boolean
    If m_excludeResources Then
        If IsNoiseUrl(Url) Then IsRecorderSuppressedUrl = True: Exit Function
    End If
    If m_excludeScripts Then IsRecorderSuppressedUrl = IsScriptUrl(Url)
End Function

Private Function IsScriptUrl(ByVal Url As String) As Boolean
    Dim p As String: p = LCase$(Url)
    Dim cut As Long
    cut = InStr(1, p, "#"): If cut > 0 Then p = Left$(p, cut - 1)
    cut = InStr(1, p, "?"): If cut > 0 Then p = Left$(p, cut - 1)
    IsScriptUrl = (Right$(p, 3) = ".js" Or Right$(p, 4) = ".mjs")
End Function

Private Function IsNoiseUrl(ByVal Url As String) As Boolean
    Dim lUrl As String: lUrl = LCase(Url)
    
    If InStr(lUrl, "/_next/static/") > 0 Or _
       InStr(lUrl, "webworker.js") > 0 Or _
       InStr(lUrl, ".png") > 0 Or InStr(lUrl, ".jpg") > 0 Or InStr(lUrl, ".jpeg") > 0 Or _
       InStr(lUrl, ".gif") > 0 Or InStr(lUrl, ".webp") > 0 Or InStr(lUrl, ".svg") > 0 Or _
       InStr(lUrl, ".css") > 0 Or InStr(lUrl, ".woff") > 0 Or InStr(lUrl, ".woff2") > 0 Or _
       InStr(lUrl, ".ico") > 0 Or Left(lUrl, 5) = "data:" Then
        IsNoiseUrl = True
        Exit Function
    End If
    
    If InStr(lUrl, "google-analytics") > 0 Or _
       InStr(lUrl, "googletagmanager") > 0 Or _
       InStr(lUrl, "doubleclick") > 0 Or _
       InStr(lUrl, "pagead") > 0 Then
        IsNoiseUrl = True
        Exit Function
    End If

    ' Keep generic tracker endpoints segment-bound to avoid hiding business APIs.
    If UrlPathHasExactSegment(lUrl, "collect") Or _
       UrlPathHasExactSegment(lUrl, "pixel") Or _
       UrlPathHasExactSegment(lUrl, "beacon") Then
        IsNoiseUrl = True
        Exit Function
    End If

    If Not m_userIgnoreNetworkPatterns Is Nothing Then
        Dim pattern As Variant
        For Each pattern In m_userIgnoreNetworkPatterns
            If UrlMatchesPattern(lUrl, CStr(pattern)) Then
                IsNoiseUrl = True
                Exit Function
            End If
        Next pattern
    End If

    IsNoiseUrl = False
End Function

Private Function UrlPathHasExactSegment( _
    ByVal Url As String, _
    ByVal segmentName As String) As Boolean

    Dim lUrl As String
    Dim lSegment As String
    Dim schemePos As Long
    Dim pathStart As Long
    Dim pathEnd As Long
    Dim queryPos As Long
    Dim fragmentPos As Long
    Dim pathText As String
    Dim needle As String
    Dim foundAt As Long
    Dim afterPos As Long
    Dim nextChar As String

    lUrl = LCase$(Url)
    lSegment = LCase$(segmentName)
    If Len(lSegment) = 0 Then Exit Function

    schemePos = InStr(1, lUrl, "://", vbBinaryCompare)
    If schemePos > 0 Then
        pathStart = InStr(schemePos + 3, lUrl, "/")
        If pathStart = 0 Then Exit Function
    Else
        pathStart = 1
    End If

    pathEnd = Len(lUrl) + 1

    queryPos = InStr(pathStart, lUrl, "?")
    If queryPos > 0 And queryPos < pathEnd Then pathEnd = queryPos

    fragmentPos = InStr(pathStart, lUrl, "#")
    If fragmentPos > 0 And fragmentPos < pathEnd Then pathEnd = fragmentPos

    pathText = Mid$(lUrl, pathStart, pathEnd - pathStart)
    needle = "/" & lSegment
    foundAt = InStr(1, pathText, needle, vbBinaryCompare)

    Do While foundAt > 0
        afterPos = foundAt + Len(needle)
        If afterPos > Len(pathText) Then
            UrlPathHasExactSegment = True
            Exit Function
        End If

        nextChar = Mid$(pathText, afterPos, 1)
        If nextChar = "/" Or nextChar = ";" Then
            UrlPathHasExactSegment = True
            Exit Function
        End If

        foundAt = InStr(foundAt + 1, pathText, needle, vbBinaryCompare)
    Loop
End Function

Private Function IsNoiseMime(ByVal mime As String) As Boolean
    Dim lMime As String: lMime = LCase(mime)
    IsNoiseMime = (InStr(lMime, "image/") > 0 Or InStr(lMime, "font/") > 0 Or InStr(lMime, "css") > 0)
End Function

' Endpoint keys drop volatile query tokens but retain high-signal rpcids so repeated API
' families collapse without losing their discriminator.
Private Function RedactPathAssignmentValues(ByVal pathText As String) As String
    ' Normalize matrix/path parameters such as:
    '   /activityi;dc_pre=ABC;ord=123 -> /activityi;dc_pre=;ord=
    '   /conversion/_dc_unique_id=ABC;_dc_ptd=XYZ -> /conversion/_dc_unique_id=;_dc_ptd=
    ' This preserves endpoint semantics/grouping without retaining volatile identifier values.
    Dim i As Long
    Dim tokenStart As Long: tokenStart = 1
    Dim result As String

    For i = 1 To Len(pathText) + 1
        Dim ch As String
        If i <= Len(pathText) Then ch = Mid$(pathText, i, 1) Else ch = vbNullString

        If ch = "/" Or ch = ";" Or i > Len(pathText) Then
            Dim token As String
            token = Mid$(pathText, tokenStart, i - tokenStart)

            Dim eqPos As Long
            eqPos = InStr(token, "=")
            If eqPos > 1 Then token = Left$(token, eqPos)

            result = result & token
            If i <= Len(pathText) Then result = result & ch
            tokenStart = i + 1
        End If
    Next i

    RedactPathAssignmentValues = result
End Function

Private Function StripUrlFragment(ByVal Url As String) As String
    Dim h As Long
    h = InStr(Url, "#")
    If h > 0 Then
        StripUrlFragment = Left$(Url, h - 1)
    Else
        StripUrlFragment = Url
    End If
End Function

Private Function NormalizeQueryShape(ByVal queryPart As String) As String
    If Len(queryPart) = 0 Then Exit Function

    Dim parts() As String
    parts = Split(queryPart, "&")

    Dim result As String
    Dim i As Long
    For i = LBound(parts) To UBound(parts)
        Dim token As String
        token = parts(i)
        If Len(token) = 0 Then GoTo NextPart

        Dim eqPos As Long
        eqPos = InStr(token, "=")

        Dim paramName As String
        Dim paramValue As String
        If eqPos > 0 Then
            paramName = Left$(token, eqPos - 1)
            paramValue = Mid$(token, eqPos + 1)
        Else
            paramName = token
            paramValue = vbNullString
        End If

        If Len(paramName) = 0 Then GoTo NextPart
        If Len(result) > 0 Then result = result & "&"

        ' Preserve parameter names while removing values. rpcids and token-shaped action values
        ' are retained: they name the RPC family/operation on multiplexed endpoints, not user data.
        If LCase$(paramName) = "rpcids" Then
            result = result & paramName & "=" & paramValue
        ElseIf LCase$(paramName) = "action" And IsOperationToken(paramValue) Then
            result = result & paramName & "=" & paramValue
        Else
            result = result & paramName & "="
        End If
NextPart:
    Next i

    NormalizeQueryShape = result
End Function

' An operation name is a short identifier; anything else (encoded, long, free text) is stripped.
Private Function IsOperationToken(ByVal v As String) As Boolean
    If Len(v) = 0 Or Len(v) > 64 Then Exit Function
    IsOperationToken = Not (v Like "*[!A-Za-z0-9_.-]*")
End Function

Private Function BodyCaptureIdentityUrl(ByVal Url As String) As String
    ' Internal BODY de-duplication identity. Query values remain available here so distinct
    ' request URLs can be captured separately, but fragments are excluded because they are not
    ' part of the HTTP request. This value is never written to the Discovery Log.
    BodyCaptureIdentityUrl = StripUrlFragment(Url)
End Function

Private Function NormalizeNavigationDetail(ByVal Url As String) As String
    ' A fragment may carry credentials (OAuth/OIDC code, tokens, state), so it is redacted as a
    ' whole; no key is classified as safe. Only a literal # delimits it (%23 does not).
    Dim h As Long
    h = InStr(Url, "#")
    If h <= 0 Then
        NormalizeNavigationDetail = NormalizeEndpointKey(Url)
        Exit Function
    End If

    Dim baseUrl As String
    baseUrl = Left$(Url, h - 1)
    If h = Len(Url) Then
        NormalizeNavigationDetail = NormalizeEndpointKey(baseUrl) & "#"
    Else
        NormalizeNavigationDetail = NormalizeEndpointKey(baseUrl) & "#<fragment-redacted>"
    End If
End Function

Private Function NormalizeEndpointKey(ByVal Url As String) As String
    On Error GoTo Fallback
    Dim s As String: s = Url
    ' Collapse data: URIs before URL parsing; embedded namespace URLs inside payloads are
    ' not real hosts.
    If Left$(LCase$(s), 5) = "data:" Then
        Dim cm As Long: cm = InStr(s, ",")
        If cm > 0 Then NormalizeEndpointKey = Left$(s, cm) Else NormalizeEndpointKey = Left$(s, 40)
        Exit Function
    End If

    ' URL fragments are client-side state and are never part of an HTTP request endpoint.
    s = StripUrlFragment(s)

    Dim p As Long: p = InStr(s, "://")
    If p > 0 Then s = Mid$(s, p + 3)
    Dim Q As Long: Q = InStr(s, "?")
    Dim pathPart As String, queryPart As String
    If Q > 0 Then
        pathPart = Left$(s, Q - 1)
        queryPart = Mid$(s, Q + 1)
    Else
        pathPart = s
        queryPart = ""
    End If
    pathPart = RedactPathAssignmentValues(pathPart)

    Dim keyStr As String: keyStr = pathPart
    If Q > 0 Then
        Dim queryShape As String
        queryShape = NormalizeQueryShape(queryPart)
        keyStr = keyStr & "?" & queryShape
    End If

    Const MAX_KEY_LEN As Long = 160
    If Len(keyStr) > MAX_KEY_LEN Then keyStr = Left$(keyStr, MAX_KEY_LEN) & "..."
    NormalizeEndpointKey = keyStr
    Exit Function
Fallback:
    NormalizeEndpointKey = StripUrlFragment(Url)
End Function


Private Function IsIdleIgnored(ByVal Url As String) As Boolean
    Dim lUrl As String: lUrl = LCase(Url)
    Dim defToks() As String: defToks = Split(DEFAULT_IGNORE_NETWORK, ",")
    Dim i As Long, t As String
    For i = LBound(defToks) To UBound(defToks)
        t = LCase(Trim$(defToks(i)))
        If Len(t) > 0 Then
            If UrlMatchesPattern(lUrl, t) Then IsIdleIgnored = True: Exit Function
        End If
    Next i
    If Not m_userIgnoreNetworkPatterns Is Nothing Then
        Dim pat As Variant
        For Each pat In m_userIgnoreNetworkPatterns
            If UrlMatchesPattern(lUrl, CStr(pat)) Then IsIdleIgnored = True: Exit Function
        Next pat
    End If
End Function

Private Function ShortId(ByVal idStr As String) As String
    If Len(idStr) = 0 Then ShortId = "-": Exit Function
    If Len(idStr) > 18 Then ShortId = Right$(idStr, 18) Else ShortId = idStr
End Function

Private Function NormalizeSuppressedKey(ByVal keyStr As String) As String
    ' SUPPRESSED is a frequency summary for filtered noise, not a full endpoint-shape log.
    ' Keep normalized host+path plus query presence, but omit query parameter names/values so
    ' ordering, repetition, or optional query fields do not split one noisy endpoint into many keys.
    Dim Q As Long
    Q = InStr(keyStr, "?")
    If Q > 0 Then keyStr = Left$(keyStr, Q)
    NormalizeSuppressedKey = keyStr
End Function

Private Sub BumpSuppressed(ByVal keyStr As String, Optional ByVal idleState As String = "")
    On Error Resume Next
    If m_recSuppByKey Is Nothing Then Exit Sub

    keyStr = NormalizeSuppressedKey(keyStr)
    If Len(idleState) > 0 Then keyStr = keyStr & " | idle=" & idleState

    If m_recSuppByKey.Exists(keyStr) Then
        m_recSuppByKey.Item(keyStr) = CLng(m_recSuppByKey.Item(keyStr)) + 1
    ElseIf m_recSuppByKey.Count < MAX_SUPPRESSED_KEYS Then
        m_recSuppByKey.Add keyStr, 1
    Else
        m_recSuppOverflowCount = m_recSuppOverflowCount + 1
    End If
    On Error GoTo 0
End Sub

Private Sub AppendSuppressedSummary()
    On Error Resume Next
    If m_recorderLogs Is Nothing Or m_recSuppByKey Is Nothing Then Exit Sub
    If m_recSuppByKey.Count = 0 And m_recSuppOverflowCount = 0 Then Exit Sub

    Dim topKeys() As String
    Dim topCounts() As Long
    ReDim topKeys(0 To MAX_SUPPRESSED_SUMMARY_LINES - 1)
    ReDim topCounts(0 To MAX_SUPPRESSED_SUMMARY_LINES - 1)

    Dim total As Double: total = CDbl(m_recSuppOverflowCount)
    Dim topUsed As Long: topUsed = 0
    Dim k As Variant
    Dim countVal As Long
    Dim insertPos As Long
    Dim i As Long

    For Each k In m_recSuppByKey.keys
        countVal = CLng(m_recSuppByKey.Item(k))
        total = total + CDbl(countVal)

        insertPos = topUsed
        For i = 0 To topUsed - 1
            If countVal > topCounts(i) Then
                insertPos = i
                Exit For
            End If
        Next i

        If insertPos < MAX_SUPPRESSED_SUMMARY_LINES Then
            If topUsed < MAX_SUPPRESSED_SUMMARY_LINES Then topUsed = topUsed + 1
            For i = topUsed - 1 To insertPos + 1 Step -1
                topCounts(i) = topCounts(i - 1)
                topKeys(i) = topKeys(i - 1)
            Next i
            topCounts(insertPos) = countVal
            topKeys(insertPos) = CStr(k)
        End If
    Next k

    Dim summaryLine As String
    summaryLine = "[end] [SUPPRESSED-TOTAL] " & Format$(total, "0") & _
                  " event(s) filtered, " & m_recSuppByKey.Count & " distinct key(s)"
    If m_recSuppOverflowCount > 0 Then
        summaryLine = summaryLine & " (+" & m_recSuppOverflowCount & _
                      " event(s) not recorded by key, key limit reached)"
    End If
    summaryLine = summaryLine & " (excludeResources=" & m_excludeResources & _
                  ", excludeScripts=" & m_excludeScripts & ")"
    m_recorderLogs.Add summaryLine

    For i = 0 To topUsed - 1
        m_recorderLogs.Add "[end] [SUPPRESSED] count=" & topCounts(i) & " | key=" & topKeys(i)
    Next i

    If m_recSuppByKey.Count > MAX_SUPPRESSED_SUMMARY_LINES Then
        m_recorderLogs.Add "[end] [SUPPRESSED] ... and " & _
                           (m_recSuppByKey.Count - MAX_SUPPRESSED_SUMMARY_LINES) & _
                           " more recorded distinct key(s)"
    End If
    On Error GoTo 0
End Sub

' v7.6: manual Discovery polling only. The same probe query as QuerySpaProbe, sent with a short
' correlation bound, no recovery retry, no ambiguous retry and no context retarget. A query that
' the browser holds across a navigation then costs at most DISCOVERY_POLL_COMMAND_TIMEOUT_MS and
' logs no [RECOVERY]; the caller treats the error as "probe unavailable" and retries later.
Private Function QuerySpaProbeForDiscoveryPoll(ByVal contextId As String) As Dictionary
    On Error GoTo failed
    Dim targetDic As New Dictionary
    targetDic.Add "context", contextId
    Dim params As New Dictionary
    params.Add "functionDeclaration", WrapInSafetyShell(GetProbeJs("query"), DISCOVERY_POLL_COMMAND_TIMEOUT_MS)
    params.Add "arguments", New Collection
    params.Add "target", targetDic
    params.Add "awaitPromise", True

    Dim rawRes As String
    rawRes = ExecuteBiDiCommand("script.callFunction", params, True, _
                                allowAmbiguousRetry:=False, _
                                allowRecoveryRetry:=False, _
                                allowContextRetarget:=False, _
                                commandTimeoutMs:=DISCOVERY_POLL_COMMAND_TIMEOUT_MS)
    Dim json As Object: Set json = ValidateProtocolResponse(rawRes, "script.callFunction")
    Dim procObj As Object: Set procObj = UnwrapSafetyShell(json, "script.callFunction")
    Dim innerJsonStr As String
    innerJsonStr = CStr(GetCleanResult(WebJsonConverter.ConvertToJson(procObj)))
    If innerJsonStr = "" Then Exit Function

    On Error Resume Next
    Set QuerySpaProbeForDiscoveryPoll = WebJsonConverter.ParseJson(innerJsonStr)
    On Error GoTo 0
    Exit Function

failed:
    Dim errNum As Long: errNum = Err.Number
    Dim errSrc As String: errSrc = Err.source
    Dim errDesc As String: errDesc = Err.description
    m_discoveryPollQueryFailures = m_discoveryPollQueryFailures + 1
    Err.Raise errNum, errSrc, errDesc
End Function

Private Function QuerySpaProbe(Optional ByVal contextId As String = "") As Dictionary
    Dim strRes As String
    strRes = CallScript(GetProbeJs("query"), Nothing, contextId, False, False, 10000, _
                           Silent:=True, allowAmbiguousRetry:=True)
    
    Dim innerJsonStr As String: innerJsonStr = CStr(GetCleanResult(strRes))
    If innerJsonStr = "" Then Set QuerySpaProbe = Nothing: Exit Function

    On Error Resume Next
    Set QuerySpaProbe = WebJsonConverter.ParseJson(innerJsonStr)
    On Error GoTo 0
End Function

' Presence of window.__vbaIdleProbe is insufficient: a framework may replace Fetch/XHR or
' the input setter while leaving the shell object behind. Missing legacy health fields are
' intentionally unhealthy so the bounded reinjection path upgrades the page probe.
Private Function IsSpaProbeReady(ByVal probe As Dictionary) As Boolean
    On Error GoTo NotReady

    If probe Is Nothing Then Exit Function
    If Not probe.Exists("active") Then Exit Function
    If Not CBool(probe("active")) Then Exit Function
    If Not probe.Exists("version") Then Exit Function
    If CLng(probe("version")) <> SPA_PROBE_VERSION Then Exit Function
    Dim healthObj As Object
    If Not TryGetObjectField(probe, "health", healthObj) Then Exit Function

    Dim health As Dictionary
    Set health = healthObj

    If Not health.Exists("versionOk") Then Exit Function
    If Not health.Exists("fetchWrapped") Then Exit Function
    If Not health.Exists("xhrWrapped") Then Exit Function
    If Not health.Exists("observerActive") Then Exit Function
    If Not health.Exists("shadowObserverReady") Then Exit Function
    If Not health.Exists("inputWrapped") Then Exit Function

    IsSpaProbeReady = CBool(health("versionOk")) And _
                      CBool(health("fetchWrapped")) And _
                      CBool(health("xhrWrapped")) And _
                      CBool(health("observerActive")) And _
                      CBool(health("shadowObserverReady")) And _
                      CBool(health("inputWrapped"))
    Exit Function

NotReady:
    IsSpaProbeReady = False
End Function

Private Function ProbeHealthFlagText(ByVal health As Object, ByVal key As String) As String
    On Error GoTo Missing
    If health Is Nothing Then GoTo Missing
    If Not health.Exists(key) Then GoTo Missing
    ProbeHealthFlagText = LCase$(CStr(CBool(health(key))))
    Exit Function
Missing:
    ProbeHealthFlagText = "missing"
    Err.Clear
End Function

Private Function BuildSpaProbeFalseFlags(ByVal health As Object) As String
    Dim keys As Variant
    keys = Array("versionOk", "fetchWrapped", "xhrWrapped", "observerActive", "shadowObserverReady", "inputWrapped")

    Dim i As Long
    Dim flagText As String
    Dim s As String
    For i = LBound(keys) To UBound(keys)
        flagText = ProbeHealthFlagText(health, CStr(keys(i)))
        If flagText <> "true" Then
            If Len(s) > 0 Then s = s & ","
            s = s & CStr(keys(i))
        End If
    Next i

    BuildSpaProbeFalseFlags = s
End Function

Private Function CompactProbeDiagnosticText(ByVal Value As String, _
                                            Optional ByVal maxChars As Long = 240) As String
    Dim s As String
    s = Replace(Value, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Trim$(s)
    If Len(s) > maxChars Then s = Left$(s, maxChars - 3) & "..."
    CompactProbeDiagnosticText = s
End Function

Private Function BuildSpaProbeHealthSummary(ByVal probe As Dictionary) As String
    On Error GoTo Malformed

    If probe Is Nothing Then
        BuildSpaProbeHealthSummary = "probe=missing | falseFlags=probeMissing"
        Exit Function
    End If

    Dim health As Object
    Call TryGetObjectField(probe, "health", health)

    Dim falseFlags As String
    falseFlags = BuildSpaProbeFalseFlags(health)
    If Len(falseFlags) = 0 Then falseFlags = "(none)"

    Dim s As String
    s = "versionOk=" & ProbeHealthFlagText(health, "versionOk") & _
        " | fetchWrapped=" & ProbeHealthFlagText(health, "fetchWrapped") & _
        " | xhrWrapped=" & ProbeHealthFlagText(health, "xhrWrapped") & _
        " | observerActive=" & ProbeHealthFlagText(health, "observerActive") & _
        " | shadowObserverReady=" & ProbeHealthFlagText(health, "shadowObserverReady") & _
        " | inputWrapped=" & ProbeHealthFlagText(health, "inputWrapped") & _
        " | falseFlags=" & falseFlags

    Dim lastHealthError As String
    Call TryGetScalarTextField(probe, "lastHealthError", lastHealthError)
    lastHealthError = CompactProbeDiagnosticText(lastHealthError)
    If Len(lastHealthError) > 0 Then s = s & " | lastHealthError=" & lastHealthError

    BuildSpaProbeHealthSummary = s
    Exit Function

Malformed:
    BuildSpaProbeHealthSummary = "probe=malformed | falseFlags=probeMalformed"
    Err.Clear
End Function

Private Sub TrackSpaProbeUnhealthy(ByVal probe As Dictionary, _
                                   ByRef ctx As Dictionary, _
                                   ByVal targetCtx As String, _
                                   Optional ByVal forceLog As Boolean = False)
    Dim summary As String
    summary = BuildSpaProbeHealthSummary(probe)

    If ctx.Exists("lastProbeHealthSummary") Then
        ctx("lastProbeHealthSummary") = summary
    Else
        ctx.Add "lastProbeHealthSummary", summary
    End If

    Dim previousSignature As String
    If ctx.Exists("lastProbeHealthSignature") Then
        previousSignature = CStr(ctx("lastProbeHealthSignature"))
    Else
        ctx.Add "lastProbeHealthSignature", vbNullString
    End If

    If forceLog Or StrComp(previousSignature, summary, vbBinaryCompare) <> 0 Then
        LogProbeDiagnosticLine "[SPA-PROBE-UNHEALTHY] " & summary & _
                               " | ctx=" & targetCtx & _
                               IIf(forceLog, " | final=true", "")
        ctx("lastProbeHealthSignature") = summary
    End If
End Sub

Private Sub ResetSpaProbeHealthBurst(ByRef ctx As Dictionary)
    If ctx.Exists("lastProbeHealthSignature") Then
        ctx("lastProbeHealthSignature") = vbNullString
    Else
        ctx.Add "lastProbeHealthSignature", vbNullString
    End If

    If ctx.Exists("lastProbeHealthSummary") Then
        ctx("lastProbeHealthSummary") = vbNullString
    Else
        ctx.Add "lastProbeHealthSummary", vbNullString
    End If
End Sub

' QuerySpaProbe drains p.changeList on every query, including an unhealthy one. Consume the
' current-version diagnostic batch before readiness decides whether the sample may influence
' consensus. This preserves [SPA-ACT] / render diagnostics without treating unhealthy metrics
' as stability evidence.
Private Sub ProcessSpaProbeChangesForDiagnostics(ByVal probe As Dictionary, _
                                                  ByRef ctx As Dictionary, _
                                                  ByVal probeSampleVbaMs As Double, _
                                                  ByVal probeSampleUncertaintyMs As Double)
    On Error GoTo Done
    If probe Is Nothing Then Exit Sub
    If Not probe.Exists("version") Then Exit Sub
    If CLng(probe("version")) <> SPA_PROBE_VERSION Then Exit Sub
    UpdatePageClockFromProbe probe, probeSampleVbaMs, probeSampleUncertaintyMs

    Dim changesObj As Object
    If Not TryGetObjectField(probe, "changes", changesObj) Then GoTo EvaluateNet
    Dim changes As Collection
    Set changes = changesObj
    If changes.Count = 0 Then GoTo EvaluateNet

    Dim v As Variant
    Dim logSummary As String
    For Each v In changes
        logSummary = logSummary & v & " "
    Next v
    logSummary = Trim$(logSummary)

    If Len(logSummary) > 500 Then logSummary = Left$(logSummary, 497) & "..."
    Dim dropped As Long, dropFirstTs As Double, dropLastTs As Double
    ReadProbeOverflow probe, dropped, dropFirstTs, dropLastTs
    logSummary = logSummary & ProbeChangeCountSuffix(changes.Count, dropped)
    If dropped > 0 And Not ctx Is Nothing Then
        If ctx.Exists("changeOverflow") Then
            ctx("changeOverflow") = CLng(ctx("changeOverflow")) + dropped
        Else
            ctx.Add "changeOverflow", dropped
        End If
    End If
    If m_debugMode Then Debug.Print "[BiDi SPA Activity] " & logSummary

    If m_isRecording Then
        Dim relTime As String
        relTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
        PushTimelineLine "[" & relTime & "] [SPA-ACT] " & logSummary
    End If

    ' Renders from an unhealthy sample are still render evidence; no idle metric uses them.
    Dim changeTimesObj As Object
    Call TryGetObjectField(probe, "changeTimes", changeTimesObj)
    Dim changeTimes As Dictionary
    If Not changeTimesObj Is Nothing Then Set changeTimes = changeTimesObj
    Dim pageOrigin As Double
    If probe.Exists("timeOrigin") Then pageOrigin = ProbeMs(probe("timeOrigin"))

    Dim ce As Variant
    Dim renderXPath As String
    renderXPath = vbNullString

    For Each ce In changes
        If Left$(CStr(ce), 4) = "DOM:" Then
            If IsContentRenderPath(Mid$(CStr(ce), 5)) Then
                If Len(renderXPath) = 0 Then renderXPath = CStr(ce)
                If pageOrigin > 0 And Not changeTimes Is Nothing Then
                    If changeTimes.Exists(CStr(ce)) Then
                        RecordContentRender pageOrigin + ProbeMs(changeTimes(CStr(ce))), CStr(ce)
                    End If
                End If
            End If
        End If
    Next ce

    ' Mutations dropped by the probe list cap are still render evidence (path unknown).
    If dropFirstTs > 0 Then
        If Len(renderXPath) = 0 Then renderXPath = OVERFLOW_RENDER_PATH
        If pageOrigin > 0 Then
            RecordContentRender pageOrigin + dropFirstTs, OVERFLOW_RENDER_PATH
            If dropLastTs > dropFirstTs Then RecordContentRender pageOrigin + dropLastTs, OVERFLOW_RENDER_PATH
        End If
    End If

    If Len(renderXPath) > 0 Then
        If m_carryoverNoteArmedThisWait And Not m_carryoverNoteEmittedThisWait And m_isRecording Then
            Dim rt As String
            rt = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
            PushTimelineLine "[" & rt & "] [SPA-CARRYOVER-NOTE]" & _
                             " reason=prev-wait-suspect | render=" & renderXPath & _
                             " | note=this-render-may-belong-to-the-previous-action"
            m_carryoverNoteEmittedThisWait = True
            m_carryoverNoteArmedThisWait = False
        End If
    End If

EvaluateNet:
    ' Renders polled before the HIT was dispatched are kept in the ring, so evaluate every sample.
    EvaluateNetToContent ctx

Done:
    Err.Clear
End Sub

' --- Network completion interval model ---

' JSON numbers with long fractions may arrive as strings; Val parses them locale-independently.
Private Function ProbeMs(ByVal v As Variant) As Double
    If IsObject(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then ProbeMs = val(v) Else ProbeMs = CDbl(v)
End Function

' Probe v44 reports entries dropped by its 50-entry list cap and the first/last dropped
' content-render timestamps (page performance.now ms) of the drained sample.
Private Sub ReadProbeOverflow(ByVal probe As Dictionary, ByRef dropped As Long, _
                              ByRef firstTs As Double, ByRef lastTs As Double)
    Dim d As Double
    dropped = 0: firstTs = 0#: lastTs = 0#
    If probe Is Nothing Then Exit Sub
    If probe.Exists("changeDropped") Then d = ProbeMs(probe("changeDropped"))
    If d > 2147483647# Then d = 2147483647#
    If d > 0# Then dropped = CLng(d)
    If probe.Exists("dropRenderFirstTs") Then firstTs = ProbeMs(probe("dropRenderFirstTs"))
    If probe.Exists("dropRenderLastTs") Then lastTs = ProbeMs(probe("dropRenderLastTs"))
End Sub

Private Function ProbeChangeCountSuffix(ByVal listed As Long, ByVal dropped As Long) As String
    ProbeChangeCountSuffix = " | n=" & CStr(listed)
    If dropped > 0 Then ProbeChangeCountSuffix = ProbeChangeCountSuffix & " | dropped=" & CStr(dropped)
End Function

' Maps VBA nowMs to page epoch ms from the probe query midpoint; also takes the probe's
' observation start for the sampled document.
Private Sub UpdatePageClockFromProbe(ByVal probe As Dictionary, ByVal probeSampleVbaMs As Double, _
                                     ByVal probeSampleUncertaintyMs As Double)
    If Not (probe.Exists("timeOrigin") And probe.Exists("now")) Then Exit Sub
    Dim origin As Double
    origin = ProbeMs(probe("timeOrigin"))
    If origin <= 0 Then Exit Sub
    m_pageEpochOffsetMs = origin + ProbeMs(probe("now")) - probeSampleVbaMs
    m_pageEpochUncertaintyMs = probeSampleUncertaintyMs
    m_pageEpochOffsetKnown = True
    If probe.Exists("observeStart") Then m_probeObserveStartEpochMs = ProbeMs(probe("observeStart"))
End Sub

' Completion interval of the network event being dispatched. Call only during dispatch, so that
' LastEventArrivalMs belongs to this event.
' lo: request.timings.timeOrigin + responseEnd (a few ms early vs the page clock; header receipt
'     for streamed bodies). hi: arrival mapped to the page clock plus mapping uncertainty, valid
'     because responseCompleted is emitted after completion.
Private Sub GetCompletionInterval(ByVal json As Object, ByRef lo As Double, ByRef hi As Double)
    Dim vOrigin As Variant, vEnd As Variant
    Dim arrivalMs As Double
    lo = 0#: hi = 0#
    On Error Resume Next
    Assign vOrigin, GetPathValue(json, "params.request.timings.timeOrigin")
    Assign vEnd, GetPathValue(json, "params.request.timings.responseEnd")
    If ProbeMs(vOrigin) > 0 And ProbeMs(vEnd) > 0 Then lo = ProbeMs(vOrigin) + ProbeMs(vEnd)
    Err.Clear
    On Error GoTo 0

    If m_pageEpochOffsetKnown Then
        arrivalMs = socket_.LastEventArrivalMs
        If arrivalMs > 0 Then hi = arrivalMs + m_pageEpochOffsetMs + m_pageEpochUncertaintyMs
    End If
    If lo > 0 And hi > 0 And lo > hi Then
        hi = 0#
    End If
End Sub

' NONE (no render), BEFORE (< lo), AFTER (> hi) or INDETERMINATE (inside the interval).
Private Function RenderRelation(ByVal renderEpochMs As Double, ByVal lo As Double, ByVal hi As Double) As String
    If renderEpochMs <= 0 Then RenderRelation = "NONE": Exit Function
    If lo > 0 And renderEpochMs < lo Then RenderRelation = "BEFORE": Exit Function
    If hi > 0 And renderEpochMs > hi Then RenderRelation = "AFTER": Exit Function
    RenderRelation = "INDETERMINATE"
End Function

' A missing render can be proven only when the whole completion interval lies within probe observation.
Private Function CompletionMayPrecedeObservation(ByVal lo As Double) As Boolean
    If m_probeObserveStartEpochMs <= 0 Or lo <= 0 Then
        CompletionMayPrecedeObservation = True
    Else
        CompletionMayPrecedeObservation = (lo < m_probeObserveStartEpochMs)
    End If
End Function

Private Function DeltaText(ByVal a As Double, ByVal b As Double) As String
    If a > 0 And b > 0 Then DeltaText = Format(a - b, "0.0") Else DeltaText = "n/a"
End Function

Private Function WidthText(ByVal lo As Double, ByVal hi As Double) As String
    If lo > 0 And hi > 0 Then WidthText = Format(hi - lo, "0.0") Else WidthText = "unbounded"
End Function

Private Sub RecordContentRender(ByVal epochMs As Double, ByVal Path As String)
    If epochMs <= 0 Then Exit Sub
    m_renderEpochRing(m_renderRingCount Mod RENDER_RING_SIZE) = epochMs
    m_renderPathRing(m_renderRingCount Mod RENDER_RING_SIZE) = Path
    If m_renderRingCount < 2147483647 Then m_renderRingCount = m_renderRingCount + 1
    If epochMs > m_lastContentRenderEpochMs Then m_lastContentRenderEpochMs = epochMs
End Sub

Private Sub RecordWaitJson(ByVal json As Object, ByVal key As String)
    Dim lo As Double, hi As Double
    GetCompletionInterval json, lo, hi
    If m_waitJsonRecords Is Nothing Then Set m_waitJsonRecords = New Collection
    If m_waitJsonRecords.Count >= 100 Then Exit Sub

    Dim arrivalMs As Double
    Dim arrivalSec As Double
    arrivalMs = socket_.LastEventArrivalMs
    If arrivalMs > 0 Then
        arrivalSec = (arrivalMs / 1000#) - m_recorderStartTime
    Else
        arrivalSec = (socket_.nowMs() / 1000#) - m_recorderStartTime
    End If

    m_waitJsonRecords.Add Array(key, arrivalSec, lo, hi, GetPathString(json, "params.request.request"))
End Sub

Private Sub ClearRenderEvidenceState()
    Set m_waitJsonRecords = Nothing
    m_renderEvidenceContextId = vbNullString
    m_lastContentRenderEpochMs = 0#
    m_renderRingCount = 0
    m_pageEpochOffsetKnown = False
    m_pageEpochOffsetMs = 0#
    m_pageEpochUncertaintyMs = 0#
    m_probeObserveStartEpochMs = 0#
End Sub

' Emits the earliest known content render at or after the armed net HIT's lower bound (or after
' its upper bound when no lower bound exists), with a delay range. Pre-wait HITs are excluded.
Private Sub EvaluateNetToContent(ByRef ctx As Dictionary)
    If Not (m_sigNetArmed And m_sigNetSeen) Then Exit Sub
    If m_sigNetContentObserved Or m_sigNetHitMs <= 0 Then Exit Sub
    If Not ctx Is Nothing Then
        If ctx.Exists("sigNetHitWasPreWait") Then
            If CBool(ctx("sigNetHitWasPreWait")) Then Exit Sub
        End If
    End If

    Dim lo As Double, hi As Double
    lo = m_sigNetLoEpochMs: hi = m_sigNetHiEpochMs
    If lo <= 0 And hi <= 0 Then Exit Sub

    Dim i As Long, n As Long
    Dim e As Double, best As Double
    Dim bestPath As String
    Dim eligible As Boolean
    n = m_renderRingCount
    If n > RENDER_RING_SIZE Then n = RENDER_RING_SIZE
    For i = 0 To n - 1
        e = m_renderEpochRing(i)
        If lo > 0 Then eligible = (e >= lo) Else eligible = (e > hi)
        If eligible Then
            If best = 0 Or e < best Then
                best = e
                bestPath = m_renderPathRing(i)
            End If
        End If
    Next i
    If best = 0 Then Exit Sub

    Dim rel As String
    Dim minDelay As Double
    Dim maxDelayText As String
    rel = RenderRelation(best, lo, hi)
    If rel = "AFTER" Then minDelay = best - hi
    If lo > 0 Then maxDelayText = Format(best - lo, "0.0") Else maxDelayText = "unbounded"

    Dim observedMs As Double
    observedMs = socket_.nowMs() - m_sigNetHitMs
    If observedMs < 0 Then observedMs = 0

    Dim line As String
    line = "[SPA-NET-TO-CONTENT] key=" & m_sigNetHitKey & _
           " | relation=" & rel & _
           " | delayMs=" & Format(minDelay, "0.0") & ".." & maxDelayText & _
           " | widthMs=" & WidthText(lo, hi) & _
           " | observedMs=" & Format(observedMs, "0") & _
           " | render=" & bestPath & _
           " | detection=poll | owner=not-asserted"
    If Not ctx Is Nothing Then
        If ctx.Exists("minStableMs") Then line = line & " | minStableMs=" & CStr(CLng(ctx("minStableMs")))
    End If
    LogSignalLine line
    m_sigNetContentObserved = True
End Sub

' Verdict over this wait's tracked json/API at STABLE. Per response, the latest observed content
' render is compared with the completion interval:
'   AFTER -> RESOLVED; inside -> INDETERMINATE; none/before -> SUSPECT, or UNOBSERVED when the
'   completion may precede probe observation. Only SUSPECT reserves the adjacent-wait hint.
Private Sub EmitRenderEvidenceVerdict(ByVal relTime As String)
    If m_waitJsonRecords Is Nothing Then Exit Sub
    If m_waitJsonRecords.Count = 0 Then Exit Sub

    Dim rec As Variant, firstSuspect As Variant, firstUnresolved As Variant
    Dim rel As String, unresolvedRel As String
    Dim nAfter As Long, nInd As Long, nUnobs As Long, nSuspect As Long
    For Each rec In m_waitJsonRecords
        rel = RenderRelation(m_lastContentRenderEpochMs, CDbl(rec(2)), CDbl(rec(3)))
        If rel = "BEFORE" Or rel = "NONE" Then
            If CompletionMayPrecedeObservation(CDbl(rec(2))) Then rel = "UNOBSERVED" Else rel = "SUSPECT"
        End If
        If rel <> "AFTER" Then MarkBodyEvidence rec, rel
        Select Case rel
            Case "AFTER"
                nAfter = nAfter + 1
            Case "INDETERMINATE"
                nInd = nInd + 1
                If IsEmpty(firstUnresolved) Then firstUnresolved = rec: unresolvedRel = rel
            Case "UNOBSERVED"
                nUnobs = nUnobs + 1
                If IsEmpty(firstUnresolved) Or unresolvedRel = "INDETERMINATE" Then firstUnresolved = rec: unresolvedRel = rel
            Case Else
                nSuspect = nSuspect + 1
                If IsEmpty(firstSuspect) Then firstSuspect = rec
        End Select
    Next rec

    Dim counts As String
    counts = " | json=" & m_waitJsonRecords.Count & " | resolved=" & nAfter & _
             " | indeterminate=" & nInd & " | unobserved=" & nUnobs & " | suspect=" & nSuspect

    If nSuspect > 0 Then
        PushTimelineLine "[" & relTime & "] [SPA-CONSENSUS-SUSPECT]" & _
                         " reason=track-json-no-content-render" & _
                         " | firstJson=" & CStr(firstSuspect(0)) & "@" & Format(firstSuspect(1), "0.00") & "s" & _
                         " | renderMinusLoMs=" & DeltaText(m_lastContentRenderEpochMs, CDbl(firstSuspect(2))) & _
                         " | widthMs=" & WidthText(CDbl(firstSuspect(2)), CDbl(firstSuspect(3))) & _
                         counts & " | note=next-content-render-may-be-stale"
        m_hasCarryoverHintForNextWait = True
        m_carryoverContextId = m_renderEvidenceContextId
    ElseIf nInd + nUnobs > 0 Then
        PushTimelineLine "[" & relTime & "] [SPA-CONSENSUS-UNRESOLVED]" & _
                         " verdict=" & unresolvedRel & _
                         " | firstJson=" & CStr(firstUnresolved(0)) & "@" & Format(firstUnresolved(1), "0.00") & "s" & _
                         " | renderMinusLoMs=" & DeltaText(m_lastContentRenderEpochMs, CDbl(firstUnresolved(2))) & _
                         " | renderMinusHiMs=" & DeltaText(m_lastContentRenderEpochMs, CDbl(firstUnresolved(3))) & _
                         " | widthMs=" & WidthText(CDbl(firstUnresolved(2)), CDbl(firstUnresolved(3))) & _
                         counts & " | note=render-order-not-determinable"
    End If
End Sub

Private Sub LogInvalidProbeSelectors(ByVal probe As Dictionary, ByVal contextId As String)
    On Error GoTo Done
    If probe Is Nothing Then Exit Sub
    If Not probe.Exists("invalidSelectors") Then Exit Sub
    If m_reportedInvalidSelectors Is Nothing Then Set m_reportedInvalidSelectors = New Dictionary

    Dim invalidItems As Collection
    Set invalidItems = probe("invalidSelectors")
    If invalidItems Is Nothing Then Exit Sub

    Dim Item As Variant
    For Each Item In invalidItems
        Dim selectorText As String: selectorText = CStr(Item)
        If Len(selectorText) > 0 Then
            If Not m_reportedInvalidSelectors.Exists(selectorText) Then
                m_reportedInvalidSelectors.Add selectorText, True
                Dim safeText As String
                safeText = Replace(Replace(selectorText, vbCr, " "), vbLf, " ")
                If Len(safeText) > 200 Then safeText = Left$(safeText, 197) & "..."
                LogProbeDiagnosticLine "[SPA-FILTER-INVALID] selector=" & safeText & _
                                       " | ctx=" & contextId
            End If
        End If
    Next Item
Done:
End Sub

' COMPLETION SIGNAL GATE
' SPA idle is negative evidence and can pass during a response-to-render gap. Arm* adds
' caller-selected positive evidence:
'   ArmContentSignal: existing subtree is rewritten.
'   ArmNetworkSignal: matching post-ARM responseCompleted arrives (OPTIONS ignored by default).
'   ArmVisibilitySignal: previously absent/hidden element becomes visible.
' A hit opens the gate and restarts minStableMs. Arms are live immediately, multiple arms
' compose with AND, and the first following SPA-idle wait consumes them on any outcome.
' Do not insert another synchronizing call between Arm* and the intended action.

' ArmContentSignal requires an existing valid target. By default only childList and
' characterData count; attribute churn is opt-in.
Public Sub ArmContentSignal(ByVal signalXPath As Variant, _
                            Optional ByVal includeAttributes As Boolean = False, _
                            Optional ByVal contextId As String = "", _
                            Optional ByVal searchShadow As Boolean = False, _
                            Optional ByVal requireUnlocker As Boolean = False)
    Const METHOD_NAME As String = "ArmContentSignal"
    Call SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, signalXPath)

    Dim js As String
    Dim locatorDesc As String
    Dim sigTarget As String
    If searchShadow Then
        ' Observes the resolved element and every ShadowRoot inside it (probe obsDeep).
        Dim pathJson As String
        pathJson = BuildShadowXPathJson(signalXPath, METHOD_NAME)
        locatorDesc = "shadowXPath=" & pathJson
        sigTarget = "ShadowXPath=" & pathJson
        js = "var p=window.__vbaIdleProbe;if(!p||!p.armShadowDomSignal)return -9;" & _
             "return p.armShadowDomSignal(" & pathJson & "," & _
             LCase$(CStr(includeAttributes)) & ");"
    Else
        sigTarget = CStr(signalXPath)
        If Len(Trim$(sigTarget)) = 0 Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, "signalXPath is empty."
        End If
        locatorDesc = "xpath=" & sigTarget
        js = "var p=window.__vbaIdleProbe;if(!p||!p.armDomSignal)return -9;" & _
             "return p.armDomSignal(" & JsStringLiteral(sigTarget) & "," & _
             LCase$(CStr(includeAttributes)) & ");"
    End If

    Dim targetCtx As String
    targetCtx = ResolveSignalContextForArm(contextId, METHOD_NAME)

    Dim rc As Long: rc = InvokeProbeArm(js, targetCtx)

    Select Case rc
        Case 0
            ClaimSignalOwner targetCtx
            If m_sigDomArmed Then LogSignalLine "[SPA-SIGNAL-ARM] type=dom | overwrite=true (previous dom arm replaced)"
            m_sigDomArmed = True: m_sigDomSeen = False: m_sigDomXPath = sigTarget
            m_sigLostWarned = False
            LogSignalLine "[SPA-SIGNAL-ARM] type=dom | " & locatorDesc & _
                          " | attributes=" & LCase$(CStr(includeAttributes)) & " | ctx=" & targetCtx
        Case -1
            LogSignalLine "[SPA-SIGNAL-ARM-FAIL] type=dom | reason=not-found | " & locatorDesc
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
                "ArmContentSignal: target element not found at arm time: " & locatorDesc & vbCrLf & _
                "This method watches an EXISTING element for rewrites. To wait for an element " & _
                "that appears only after the action, use ArmVisibilitySignal instead."
        Case -2
            LogSignalLine "[SPA-SIGNAL-ARM-FAIL] type=dom | reason=invalid-xpath | " & locatorDesc
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
                "ArmContentSignal: invalid XPath expression: " & locatorDesc
        Case Else
            LogSignalLine "[SPA-SIGNAL-ARM-FAIL] type=dom | reason=probe-unavailable | " & locatorDesc
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
                "ArmContentSignal: SPA probe unavailable in the target context (rc=" & rc & ")."
    End Select
End Sub

' ArmNetworkSignal uses the shared URL-pattern syntax and matches before ignore filters.
' A queued response whose socket arrival predates ARM cannot satisfy the signal.
' A default arm ignores OPTIONS; specify requestMethod:="POST" for POST-only APIs.
' Arrival is not rendering; increase the tail or combine with a DOM signal when needed.
Public Sub ArmNetworkSignal(ByVal urlPattern As String, _
                            Optional ByVal contextId As String = "", _
                            Optional ByVal allowContextless As Boolean = False, _
                            Optional ByVal requestMethod As String = "")
    If Len(Trim$(urlPattern)) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:ArmNetworkSignal", "urlPattern is empty."
    End If

    Dim targetCtx As String
    targetCtx = ResolveSignalContextForArm(contextId, "ArmNetworkSignal")

    ' Ensure responseCompleted is subscribed even without the recorder; otherwise a network
    ' arm would silently never fire.
    Me.ExecuteSessionSubscribe Array("network.responseCompleted"), , True

    ClaimSignalOwner targetCtx
    If m_sigNetArmed Then LogSignalLine "[SPA-SIGNAL-ARM] type=net | overwrite=true (previous net arm replaced)"
    m_sigNetArmMs = socket_.nowMs()
    m_sigNetArmed = True: m_sigNetSeen = False: m_sigNetPattern = urlPattern
    m_sigNetHitMs = 0#: m_sigNetHitKey = "": m_sigNetContentObserved = False: m_sigNetLoEpochMs = 0#: m_sigNetHiEpochMs = 0#
    m_sigNetContextMissWarned = False
    m_sigNetStaleWarned = False: m_sigNetMethodWarned = False
    m_sigNetExpectedMethod = UCase$(Trim$(requestMethod))
    m_sigNetAllowContextless = allowContextless
    LogSignalLine "[SPA-SIGNAL-ARM] type=net | pattern=" & urlPattern & _
                  " | ctx=" & targetCtx & _
                  " | method=" & IIf(Len(m_sigNetExpectedMethod) > 0, m_sigNetExpectedMethod, "non-OPTIONS") & _
                  IIf(allowContextless, " | allowContextless=true", "")
End Sub

' ArmVisibilitySignal rejects an already-visible target because that would silently
' behave as an ungated wait. The XPath is polled only until the first visibility latch.
Public Sub ArmVisibilitySignal(ByVal signalXPath As Variant, _
                               Optional ByVal contextId As String = "", _
                               Optional ByVal searchShadow As Boolean = False, _
                               Optional ByVal requireUnlocker As Boolean = False)
    Const METHOD_NAME As String = "ArmVisibilitySignal"
    Call SelectElementLocatorKind(searchShadow, requireUnlocker, METHOD_NAME, signalXPath)

    Dim js As String
    Dim locatorDesc As String
    Dim sigTarget As String
    If searchShadow Then
        ' Re-resolved through every ShadowRoot on each poll until the first latch (opt-in cost).
        Dim pathJson As String
        pathJson = BuildShadowXPathJson(signalXPath, METHOD_NAME)
        locatorDesc = "shadowXPath=" & pathJson
        sigTarget = "ShadowXPath=" & pathJson
        js = "var p=window.__vbaIdleProbe;if(!p||!p.armShadowVisSignal)return -9;" & _
             "return p.armShadowVisSignal(" & pathJson & ");"
    Else
        sigTarget = CStr(signalXPath)
        If Len(Trim$(sigTarget)) = 0 Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, "signalXPath is empty."
        End If
        locatorDesc = "xpath=" & sigTarget
        js = "var p=window.__vbaIdleProbe;if(!p||!p.armVisSignal)return -9;" & _
             "return p.armVisSignal(" & JsStringLiteral(sigTarget) & ");"
    End If

    Dim targetCtx As String
    targetCtx = ResolveSignalContextForArm(contextId, METHOD_NAME)

    Dim rc As Long: rc = InvokeProbeArm(js, targetCtx)

    Select Case rc
        Case 0
            ClaimSignalOwner targetCtx
            If m_sigVisArmed Then LogSignalLine "[SPA-SIGNAL-ARM] type=vis | overwrite=true (previous vis arm replaced)"
            m_sigVisArmed = True: m_sigVisSeen = False: m_sigVisXPath = sigTarget
            m_sigLostWarned = False
            LogSignalLine "[SPA-SIGNAL-ARM] type=vis | " & locatorDesc & " | ctx=" & targetCtx
        Case -3
            LogSignalLine "[SPA-SIGNAL-ARM-FAIL] type=vis | reason=already-visible | " & locatorDesc
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
                "ArmVisibilitySignal: target is ALREADY visible at arm time: " & locatorDesc & vbCrLf & _
                "Waiting for the appearance of something already visible is meaningless and " & _
                "would open the gate instantly. To wait for this element's content to be " & _
                "REWRITTEN, use ArmContentSignal instead."
        Case -2
            LogSignalLine "[SPA-SIGNAL-ARM-FAIL] type=vis | reason=invalid-xpath | " & locatorDesc
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
                "ArmVisibilitySignal: invalid XPath expression: " & locatorDesc
        Case Else
            LogSignalLine "[SPA-SIGNAL-ARM-FAIL] type=vis | reason=probe-unavailable | " & locatorDesc
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & METHOD_NAME, _
                "ArmVisibilitySignal: SPA probe unavailable in the target context (rc=" & rc & ")."
    End Select
End Sub

' DisarmSignal is abnormal-flow cleanup; normal arms are consumed automatically by the
' next SPA-idle wait.
Public Sub DisarmSignal(Optional ByVal contextId As String = "")
    Dim wasArmed As Boolean
    wasArmed = AnySignalArmed()

    Dim ownerCtx As String
    If wasArmed Then
        ownerCtx = m_signalOwnerContextId
        If Len(Trim$(contextId)) > 0 Then
            Dim requestedCtx As String: requestedCtx = ResolveTargetContext(contextId)
            If StrComp(requestedCtx, ownerCtx, vbBinaryCompare) <> 0 Then
                Err.Raise ERR_ACTION_FAILED, "BiDi:DisarmSignal", _
                    "DisarmSignal context does not own the active completion signals." & vbCrLf & _
                    "Owner: " & ownerCtx & vbCrLf & "Requested: " & requestedCtx
            End If
        End If
    Else
        ownerCtx = ResolveTargetContext(contextId)
    End If

    ResetSignalState

    ' Browser-side disarm is best-effort because a dead context already lost its observer.
    On Error Resume Next
    Call CallScript("var p=window.__vbaIdleProbe;if(p&&p.disarmSignal)p.disarmSignal();return 0;", _
                    Nothing, ownerCtx, False, False, 5000, _
                    Silent:=True, allowAmbiguousRetry:=True)
    On Error GoTo 0

    If wasArmed Then LogSignalLine "[SPA-SIGNAL-DISARM] scope=all | by=user | ctx=" & ownerCtx
End Sub

' Consume all arm types after WriteSpaWaitEnd on every SPA-wait outcome. Cleanup always
' targets the saved owner, even if a caller accidentally supplies a different context.
Private Sub ConsumeSignalArms(Optional ByVal contextId As String = "")
    If Not AnySignalArmed() Then Exit Sub

    Dim ownerCtx As String: ownerCtx = m_signalOwnerContextId
    If Len(ownerCtx) = 0 Then ownerCtx = ResolveTargetContext(contextId)

    ResetSignalState

    On Error Resume Next
    Call CallScript("var p=window.__vbaIdleProbe;if(p&&p.disarmSignal)p.disarmSignal();return 0;", _
                    Nothing, ownerCtx, False, False, 5000, _
                    Silent:=True, allowAmbiguousRetry:=True)
    On Error GoTo 0
End Sub

' Carryover render detection accepts targeted nested childList paths, not html/body root
' churn. Ancestor-ID paths are always considered targeted.
Private Function IsContentRenderPath(ByVal domPath As String) As Boolean
    Dim p As String: p = Trim$(domPath)
    If Len(p) = 0 Then IsContentRenderPath = False: Exit Function

    ' Head metadata is not visible page content. In particular, a title mutation must not clear
    ' SUSPECT state or satisfy NET-TO-CONTENT merely because /html/head/title has depth >= 3.
    Dim pLower As String: pLower = LCase$(p)
    If InStr(pLower, "/head[") > 0 Or InStr(pLower, "/title[") > 0 Then
        IsContentRenderPath = False
        Exit Function
    End If

    If InStr(p, "[@id=") > 0 Then IsContentRenderPath = True: Exit Function
    Dim segs() As String, i As Long, depth As Long
    segs = Split(p, "/")
    For i = LBound(segs) To UBound(segs)
        If Len(segs(i)) > 0 Then depth = depth + 1
    Next
    IsContentRenderPath = (depth >= 3)
End Function

Private Function AnySignalArmed() As Boolean
    AnySignalArmed = (m_sigDomArmed Or m_sigNetArmed Or m_sigVisArmed)
End Function

Private Function ResolveSignalContextForArm(ByVal contextId As String, _
                                            ByVal callerName As String) As String
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    If Len(targetCtx) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  callerName & ": unable to resolve the target browsing context."
    End If

    If AnySignalArmed() Then
        If Len(m_signalOwnerContextId) = 0 Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                      callerName & ": active completion signals have no owner context."
        End If
        If StrComp(targetCtx, m_signalOwnerContextId, vbBinaryCompare) <> 0 Then
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                callerName & ": completion signals cannot span browsing contexts." & vbCrLf & _
                "Owner: " & m_signalOwnerContextId & vbCrLf & "Requested: " & targetCtx
        End If
    End If

    ResolveSignalContextForArm = targetCtx
End Function

Private Sub ClaimSignalOwner(ByVal targetCtx As String)
    If Len(m_signalOwnerContextId) = 0 Then m_signalOwnerContextId = targetCtx
End Sub

Private Sub ValidateSignalWaitContext(ByVal targetCtx As String, _
                                      Optional ByVal callerName As String = "WaitForNetworkIdleSpa")
    If Not AnySignalArmed() Then Exit Sub

    If Len(m_signalOwnerContextId) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                  "Active completion signals have no owner context."
    End If

    If StrComp(targetCtx, m_signalOwnerContextId, vbBinaryCompare) <> 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
            "The requested context does not own the active completion signals." & vbCrLf & _
            "Owner: " & m_signalOwnerContextId & vbCrLf & "Requested: " & targetCtx
    End If
End Sub

Private Function BeginSignalCarryoverDiagnostic(ByVal actionName As String, _
                                                ByVal targetCtx As String, _
                                                ByRef domSeenBefore As Boolean, _
                                                ByRef netSeenBefore As Boolean, _
                                                ByRef visSeenBefore As Boolean) As Boolean
    If Not AnySignalArmed() Then Exit Function

    ValidateSignalWaitContext targetCtx, actionName

    domSeenBefore = m_sigDomSeen
    netSeenBefore = m_sigNetSeen
    visSeenBefore = m_sigVisSeen

    LogSignalLine "[SPA-SIGNAL-CARRYOVER] action=" & actionName & _
                  " | ownerCtx=" & m_signalOwnerContextId & _
                  " | state=" & BuildSignalEndDesc()
    BeginSignalCarryoverDiagnostic = True
End Function

Private Sub EndSignalCarryoverDiagnostic(ByVal actionName As String, _
                                         ByVal diagnosticActive As Boolean, _
                                         ByVal domSeenBefore As Boolean, _
                                         ByVal netSeenBefore As Boolean, _
                                         ByVal visSeenBefore As Boolean)
    If Not diagnosticActive Then Exit Sub

    Dim hitTypes As String
    If m_sigDomArmed And Not domSeenBefore And m_sigDomSeen Then hitTypes = "dom"
    If m_sigNetArmed And Not netSeenBefore And m_sigNetSeen Then
        If Len(hitTypes) > 0 Then hitTypes = hitTypes & ","
        hitTypes = hitTypes & "net"
    End If
    If m_sigVisArmed And Not visSeenBefore And m_sigVisSeen Then
        If Len(hitTypes) > 0 Then hitTypes = hitTypes & ","
        hitTypes = hitTypes & "vis"
    End If

    If Len(hitTypes) > 0 Then
        LogSignalLine "[SPA-SIGNAL-CARRYOVER-HIT] action=" & actionName & _
                      " | type=" & hitTypes & _
                      " | state=" & BuildSignalEndDesc()
    End If
End Sub

Private Sub ResetSignalState()
    m_sigDomArmed = False: m_sigDomSeen = False: m_sigDomXPath = ""
    m_sigNetArmed = False: m_sigNetSeen = False: m_sigNetPattern = ""
    m_sigNetArmMs = 0#: m_sigNetExpectedMethod = ""
    m_sigNetStaleWarned = False: m_sigNetMethodWarned = False
    m_sigNetHitMs = 0#: m_sigNetHitKey = "": m_sigNetContentObserved = False: m_sigNetLoEpochMs = 0#: m_sigNetHiEpochMs = 0#
    m_sigVisArmed = False: m_sigVisSeen = False: m_sigVisXPath = ""
    m_signalOwnerContextId = ""
    m_sigLostWarned = False
    m_sigNetContextMissWarned = False
    m_sigNetAllowContextless = False
End Sub

Private Function InvokeProbeArm(ByVal jsBody As String, ByVal contextId As String) As Long
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)

    Call PrepareProbeForAction(targetCtx)

    Dim strRes As String
    strRes = CallScript(jsBody, Nothing, targetCtx, False, False, 10000, _
                           Silent:=True, allowAmbiguousRetry:=True)

    Dim v As Variant: v = GetCleanResult(strRes)
    If IsEmpty(v) Then
        InvokeProbeArm = -9
    Else
        InvokeProbeArm = CLng(v)
    End If
End Function

Private Function BuildSignalArmDesc() As String
    Dim s As String
    If m_sigDomArmed Then s = "dom"
    If m_sigNetArmed Then s = s & IIf(Len(s) > 0, ",", "") & "net"
    If m_sigVisArmed Then s = s & IIf(Len(s) > 0, ",", "") & "vis"
    BuildSignalArmDesc = s
End Function

Private Function BuildSignalEndDesc() As String
    Dim s As String
    If m_sigDomArmed Then s = "dom:" & IIf(m_sigDomSeen, "hit", "miss")
    If m_sigNetArmed Then s = s & IIf(Len(s) > 0, ",", "") & "net:" & IIf(m_sigNetSeen, "hit", "miss")
    If m_sigVisArmed Then s = s & IIf(Len(s) > 0, ",", "") & "vis:" & IIf(m_sigVisSeen, "hit", "miss")
    BuildSignalEndDesc = s
End Function

' Fatal Reset clears more than the ordinary SPA completion arms. Build one concise
' pre-reset snapshot so diagnostics do not falsely imply that only SPA state was lost.
Private Function BuildFatalResetDroppedArmsDesc() As String
    Dim s As String
    Dim spaDesc As String

    spaDesc = BuildSignalEndDesc()
    If Len(spaDesc) > 0 Then s = "spa(" & spaDesc & ")"

    If m_fileDlgArmed Then
        s = s & IIf(Len(s) > 0, ",", "") & "fileDialog:armed"
    ElseIf m_fileDlgSeen Then
        s = s & IIf(Len(s) > 0, ",", "") & "fileDialog:seen"
    End If

    If m_downloadArmed Then
        s = s & IIf(Len(s) > 0, ",", "") & "download:armed"
    ElseIf m_downloadBatchActive And m_downloadStartedCount > 0 Then
        s = s & IIf(Len(s) > 0, ",", "") & "download:started"
    End If

    If m_newContextArmed Then
        s = s & IIf(Len(s) > 0, ",", "") & "newContext:armed"
    ElseIf m_newContextSeen Then
        s = s & IIf(Len(s) > 0, ",", "") & "newContext:seen"
    End If

    If m_navHttpCaptureArmed Then
        s = s & IIf(Len(s) > 0, ",", "") & "navigationHttp:armed"
    ElseIf m_navHttpCaptureInProgress Then
        s = s & IIf(Len(s) > 0, ",", "") & "navigationHttp:active"
    End If

    If Len(s) = 0 Then s = "(none)"
    BuildFatalResetDroppedArmsDesc = s
End Function

' HUD pending-signal text is derived from the same arm/latch flags as consensus, so a
' closed gate cannot be displayed as Stable.
Private Function BuildSignalPendingDesc() As String
    Dim s As String
    If m_sigDomArmed And Not m_sigDomSeen Then s = "dom"
    If m_sigNetArmed And Not m_sigNetSeen Then s = s & IIf(Len(s) > 0, ",", "") & "net"
    If m_sigVisArmed And Not m_sigVisSeen Then s = s & IIf(Len(s) > 0, ",", "") & "vis"
    BuildSignalPendingDesc = s
End Function

' Critical incident selection is deliberately narrow so this ring cannot become a second
' high-rate Discovery Log. It retains one-shot capture/fatal evidence even when recording is OFF.
Private Function DownloadForensicGraceActive() As Boolean
    If Not m_downloadForensicGraceArmed Then Exit Function
    On Error GoTo Unavailable
    If socket_.elapsedMs(m_downloadForensicFailureTick) <= DOWNLOAD_FORENSIC_GRACE_MS Then
        DownloadForensicGraceActive = True
    Else
        m_downloadForensicGraceArmed = False
    End If
    Exit Function
Unavailable:
    m_downloadForensicGraceArmed = False
End Function

Private Function IsForensicIncidentSignal(ByVal line As String) As Boolean
    If InStr(1, line, "[DOWNLOAD-", vbBinaryCompare) = 1 Then
        If InStr(1, line, "[DOWNLOAD-BATCH-", vbBinaryCompare) = 1 Then
            IsForensicIncidentSignal = True
        Else
            IsForensicIncidentSignal = m_downloadBatchActive Or DownloadForensicGraceActive()
        End If
        Exit Function
    End If

    IsForensicIncidentSignal = _
        (InStr(1, line, "[FATAL-RESET]", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[FILE-DIALOG-", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[NEW-CONTEXT-", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[TRANSPORT-OVERSIZE]", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[CORRELATION-TIMEOUT]", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[AUTOCLICKER-AMBIGUOUS]", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[AUTOCLICKER-CONTAINMENT-FAILED]", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[AUTOCLICKER-SUPPRESSOR-RESIDUAL]", vbBinaryCompare) = 1 Or _
         InStr(1, line, "[SHUTDOWN-CAPTURE-ABANDON]", vbBinaryCompare) = 1)
End Function

Private Sub EnsureForensicIncidentLog()
    If m_forensicIncidentLogs Is Nothing Then Set m_forensicIncidentLogs = New Collection
End Sub

' Forensic logging is best-effort and must never change the outcome of the operation being
' diagnosed. The ring is bounded by count and each line is independently capped.
Private Sub PushForensicIncidentLine(ByVal line As String)
    On Error Resume Next
    EnsureForensicIncidentLog

    Dim storedLine As String
    storedLine = Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & line
    If Len(storedLine) > MAX_FORENSIC_INCIDENT_LINE_CHARS Then
        storedLine = Left$(storedLine, MAX_FORENSIC_INCIDENT_LINE_CHARS - 14) & "...(truncated)"
    End If

    If m_forensicIncidentLogs.Count >= MAX_FORENSIC_INCIDENT_LOG_SIZE Then
        m_forensicIncidentLogs.Remove 1
        m_forensicIncidentDroppedHeadCount = m_forensicIncidentDroppedHeadCount + 1
    End If
    m_forensicIncidentLogs.Add storedLine
    On Error GoTo 0
End Sub

' LogSignalLine remains the Discovery Log/developer-trace path, but selected critical markers are
' also copied to the independent forensic ring regardless of m_isRecording or DebugMode.
Private Sub LogSignalLine(ByVal line As String, _
                          Optional ByVal skipTimeline As Boolean = False)
    If IsForensicIncidentSignal(line) Then PushForensicIncidentLine line

    If m_isRecording And Not skipTimeline Then
        Dim relTime As String
        relTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
        PushTimelineLine "[" & relTime & "] " & line
    End If
    If m_debugMode Then Debug.Print "BiDi Signal: " & line
End Sub

Private Sub LogProbeDiagnosticLine(ByVal line As String)
    If m_isRecording Then
        Dim relTime As String
        relTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
        PushTimelineLine "[" & relTime & "] " & line
    End If
    If m_debugMode Then Debug.Print "BiDi: " & line
End Sub

' Action advisories share the recorder/developer-trace path but do not alter action success.
Private Sub LogActionDiagnosticLine(ByVal line As String)
    If m_isRecording Then
        Dim relTime As String
        relTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
        PushTimelineLine "[" & relTime & "] " & line
    End If
    If m_debugMode Then Debug.Print "BiDi: " & line
End Sub

' Advisory-only postcondition check for the fast bulk-input path. Never raises into the
' completed action: failure to inspect is less important than preserving the original result.
Private Sub LogInputValueMismatchBestEffort(ByVal locatorKind As ElementLocatorKind, _
                                             ByVal locator As Variant, _
                                             ByVal expectedValue As String, _
                                             ByVal searchTimeoutMs As Long, _
                                             ByVal contextId As String, _
                                             ByVal callerName As String)
    On Error Resume Next
    Err.Clear

    Dim postSharedId As String
    postSharedId = ResolveElementSharedId( _
        locatorKind, locator, contextId, searchTimeoutMs, callerName & ":postcheck", _
        preferVisible:=PrefersVisibleTarget("input"))

    Dim readArgs As Collection
    Set readArgs = NewElementArgs(postSharedId, "value")

    Dim readRaw As String
    readRaw = CallScript(GetActionJs("get_property"), readArgs, contextId, False, False, 5000, _
                         Silent:=True, allowAmbiguousRetry:=True)

    Dim actualValue As Variant
    actualValue = GetCleanResult(readRaw)

    Dim inspectErr As Long: inspectErr = Err.Number
    Err.Clear
    On Error GoTo 0

    If inspectErr <> 0 Then Exit Sub
    If IsEmpty(actualValue) Or IsNull(actualValue) Or IsObject(actualValue) Then Exit Sub

    Dim actualText As String: actualText = CStr(actualValue)
    If StrComp(actualText, expectedValue, vbBinaryCompare) <> 0 Then
        Dim locatorNote As String
        If locatorKind = ElementLocatorXPath Then
            locatorNote = " | xpath=" & CStr(locator)
        Else
            locatorNote = " | locator=" & ElementLocatorKindName(locatorKind)
        End If
        LogActionDiagnosticLine "[INPUT-VALUE-MISMATCH] exactMatch=false" & _
                                " | expectedLen=" & CStr(Len(expectedValue)) & _
                                " | actualLen=" & CStr(Len(actualText)) & locatorNote
    End If
End Sub

' Called only after lazy_scroll returned False. The secondary read is best-effort and cannot
' change the completed action outcome. The browser-side diagnostic object is reset on each run.
Private Sub LogLazyScrollUnstableBestEffort(ByVal contextId As String, _
                                             ByVal budgetMs As Long, _
                                             ByVal pollMs As Long)
    Dim line As String
    line = "[LAZY-SCROLL-UNSTABLE] convergence=false" & _
           " | budgetMs=" & CStr(budgetMs) & _
           " | pollMs=" & CStr(pollMs)

    On Error Resume Next
    Err.Clear

    Dim diagRaw As String
    diagRaw = CallScript( _
        "const d=window.__vbaLazyScrollDiag;return d?JSON.stringify(d):'';", _
        Nothing, contextId, False, False, 5000, Silent:=True, allowAmbiguousRetry:=True)

    Dim diagText As Variant
    diagText = GetCleanResult(diagRaw)

    If Err.Number = 0 And Not IsEmpty(diagText) And Not IsNull(diagText) And Not IsObject(diagText) Then
        If Len(CStr(diagText)) > 0 Then
            Dim diag As Object
            Set diag = WebJsonConverter.ParseJson(CStr(diagText))
            If Err.Number = 0 And Not diag Is Nothing Then
                If diag.Exists("lastHeight") Then line = line & " | lastHeight=" & CStr(diag("lastHeight"))
                If diag.Exists("elapsedMs") Then line = line & " | elapsedMs=" & CStr(diag("elapsedMs"))
            End If
        End If
    End If

    Err.Clear
    On Error GoTo 0

    LogActionDiagnosticLine line
End Sub

Private Function JsStringLiteral(ByVal s As String) As String
    Dim t As String
    t = Replace(s, "\", "\\")
    t = Replace(t, """", "\""")
    t = Replace(t, vbCr, "\r")
    t = Replace(t, vbLf, "\n")
    JsStringLiteral = """" & t & """"
End Function

Public Sub WaitForNetworkIdleSpa(ByVal minStableMs As Long, _
                                 ByVal maxTimeoutMs As Long, _
                                 Optional ByVal contextId As String = "")
    
    ' Preserve the historical zero-means-default contract without emitting warnings.
    ' Positive values below 50 ms remain valid for backward compatibility.
    If minStableMs = 0 Then
        minStableMs = DEFAULT_IDLE_STABLE_MS
    Else
        minStableMs = SanitizeMs(minStableMs, "minStableMs", DEFAULT_IDLE_STABLE_MS, 1)
    End If

    If maxTimeoutMs = 0 Then
        maxTimeoutMs = DEFAULT_IDLE_TIMEOUT_MS
    Else
        maxTimeoutMs = SanitizeMs(maxTimeoutMs, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS, 1)
    End If
    
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    ValidateSignalWaitContext targetCtx

    ' Do not let a large navigation burst monopolize the caller before SPA consensus begins.
    DrainNonBlockingRecorderQueue

    Dim waitCtx As New Dictionary
    waitCtx.Add "contextId", targetCtx
    waitCtx.Add "minStableMs", minStableMs
    waitCtx.Add "stableStart", socket_.nowMs()
    ' A confirmation window begins only at the first sampled state that actually satisfies
    ' network-idle + DOM-quiet + signal-gate. Unsampled time since WAIT-BEGIN is not evidence.
    waitCtx.Add "stableWindowStarted", False
    waitCtx.Add "missingProbeCount", 0 ' Used for multi-stage JIT recovery
    ' Pre-seeded metrics are diagnostic only and guarantee a complete END line.
    waitCtx.Add "lastJsIdleDuration", 0#
    waitCtx.Add "lastStableWindowMs", 0#
    waitCtx.Add "lastInflFetch", 0
    waitCtx.Add "lastInflXhr", 0
    waitCtx.Add "lastProbeHealthSignature", vbNullString
    waitCtx.Add "lastProbeHealthSummary", vbNullString
    waitCtx.Add "probeHealthy", False
    waitCtx.Add "probeInitializingActive", False
    waitCtx.Add "probeInitializingSinceMs", 0#
    waitCtx.Add "probeInitializations", 0
    waitCtx.Add "probeInitializationAttempts", 0
    waitCtx.Add "probeUnhealthyActive", False
    waitCtx.Add "probeUnhealthySinceMs", 0#
    waitCtx.Add "probeDetectedUnhealthyMs", 0#
    waitCtx.Add "probeRecoveries", 0
    waitCtx.Add "probeRecoveryAttempts", 0
    ' Network hits latch asynchronously. Reset the sampled confirmation window once on the first
    ' poll that sees the hit; pre-wait hits are handled by the first qualifying sampled poll.
    waitCtx.Add "sigNetAcked", m_sigNetSeen
    ' A network hit that predates WAIT-BEGIN opens the gate, but it is deliberately excluded
    ' from NET-TO-CONTENT timing diagnostics. Unsampled WAIT-BEGIN time never governs consensus.
    waitCtx.Add "sigNetHitWasPreWait", (m_sigNetArmed And m_sigNetSeen)

    ' A carryover reservation belongs to the context that produced the SUSPECT and is
    ' consumable only by the immediately next wait in that same context. A different-context
    ' next wait consumes (drops) the reservation rather than extending it further.
    Dim carryoverOwnerCtx As String
    carryoverOwnerCtx = m_carryoverContextId

    ' Render timing evidence belongs to one browsing context. A different-context wait must
    ' not reuse the previous context's render history or probe observation start. The page/QPC
    ' clock mapping is intentionally retained because it is not render-history ownership state.
    If StrComp(m_renderEvidenceContextId, targetCtx, vbBinaryCompare) <> 0 Then
        m_lastContentRenderEpochMs = 0#
        m_renderRingCount = 0
        m_probeObserveStartEpochMs = 0#
    End If
    m_renderEvidenceContextId = targetCtx

    m_carryoverNoteArmedThisWait = m_hasCarryoverHintForNextWait And _
                                    Len(carryoverOwnerCtx) > 0 And _
                                    (StrComp(carryoverOwnerCtx, targetCtx, vbBinaryCompare) = 0)
    m_carryoverNoteEmittedThisWait = False
    m_hasCarryoverHintForNextWait = False
    m_carryoverContextId = vbNullString
    Set m_waitJsonRecords = Nothing
    
    ' Log effective per-operation minStableMs/maxTimeoutMs, not only class defaults.
    If m_isRecording Then
        Dim beginRelTime As String
        beginRelTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
        ' BEGIN includes armed types only for gated waits.
        Dim sigArmDesc As String: sigArmDesc = BuildSignalArmDesc()
        waitCtx.Add "bodySpanBeginSec", (socket_.nowMs() / 1000) - m_recorderStartTime
        PushTimelineLine "[" & beginRelTime & "] [SPA-WAIT-BEGIN] minStableMs=" & minStableMs & _
                         " | maxTimeoutMs=" & maxTimeoutMs & _
                         IIf(Len(sigArmDesc) > 0, " | signal=" & sigArmDesc, "") & _
                         " | ctx=" & targetCtx
    End If

    MasterWaitEngine WaitMode_SpaIdle, maxTimeoutMs, 100, waitCtx
End Sub

Private Function EvaluateSpaIdleCondition(ByVal probe As Dictionary, _
                                          ByRef ctx As Dictionary, _
                                          ByVal currentMs As Double) As Boolean
    Dim jsNow As Double, lastActivityTs As Double, jsIdleDuration As Double
    Dim inflFetch As Long, inflXhr As Long
    Dim netIdle As Boolean, activityStable As Boolean

    Dim minStableMs As Long: minStableMs = CLng(ctx("minStableMs"))
    
    jsNow = CDbl(probe("now"))
    lastActivityTs = CDbl(probe("lastMutationTs"))
    inflFetch = CLng(probe("inflightFetchCount"))
    inflXhr = CLng(probe("inflightXhrCount"))
    
    If probe.Exists("inflightUrls") Then
        Set ctx("lastInflightUrls") = probe("inflightUrls")
    End If
    
    jsIdleDuration = jsNow - lastActivityTs

    ' Cached exit metrics are diagnostic and never influence consensus.
    ctx("lastJsIdleDuration") = jsIdleDuration
    ctx("lastInflFetch") = inflFetch
    ctx("lastInflXhr") = inflXhr

    ' Cache the latest poll only as a diagnostic sample. A network event can arrive between
    ' polls, so this value must never be presented as quietAtHit for a net signal.
    m_lastProbeQuietMs = jsIdleDuration
    m_lastProbeSampleMs = currentMs
    m_lastProbeContextId = CStr(ctx("contextId"))

    LogInvalidProbeSelectors probe, CStr(ctx("contextId"))

    ' Every signal hit opens the gate and resets stableStart, guaranteeing a full quiet
    ' window after the evidence rather than one polling interval.
    If m_sigDomArmed Or m_sigVisArmed Then
        ' Navigation destroys browser-side arms. Do not silently re-arm or un-gate; keep the
        ' gate closed, log SPA-SIGNAL-LOST, and let the wait time out visibly.
        Dim probeSigArmed As Boolean, probeVisArmed As Boolean
        If probe.Exists("sigArmed") Then probeSigArmed = CBool(probe("sigArmed"))
        If probe.Exists("visArmed") Then probeVisArmed = CBool(probe("visArmed"))
        If ((m_sigDomArmed And Not m_sigDomSeen And Not probeSigArmed) Or _
            (m_sigVisArmed And Not m_sigVisSeen And Not probeVisArmed)) And _
           Not m_sigLostWarned Then
            m_sigLostWarned = True
            LogSignalLine "[SPA-SIGNAL-LOST] reason=probe-reinjected (navigation?) | gate stays closed; expect TIMEOUT signal=miss"
        End If
    End If
    If m_sigDomArmed And Not m_sigDomSeen Then
        If probe.Exists("sigCount") Then
            If CLng(probe("sigCount")) > 0 Then
                m_sigDomSeen = True
                ctx("stableStart") = currentMs   ' reset: full window after the hit
                ctx("stableWindowStarted") = False
                LogSignalLine "[SPA-SIGNAL-HIT] type=dom | count=" & CLng(probe("sigCount")) & _
                              " | quietAtHit=" & Format(jsIdleDuration, "0") & "ms"
            End If
        End If
    End If
    If m_sigVisArmed And Not m_sigVisSeen Then
        If probe.Exists("visSeen") Then
            If CBool(probe("visSeen")) Then
                m_sigVisSeen = True
                ctx("stableStart") = currentMs   ' reset: full window after the hit
                ctx("stableWindowStarted") = False
                LogSignalLine "[SPA-SIGNAL-HIT] type=vis | quietAtHit=" & Format(jsIdleDuration, "0") & "ms"
            End If
        End If
    End If
    If m_sigNetArmed And m_sigNetSeen Then
        If ctx.Exists("sigNetAcked") Then
            If Not CBool(ctx("sigNetAcked")) Then
                ctx("sigNetAcked") = True
                ctx("stableStart") = currentMs   ' reset: full window after the hit
                ctx("stableWindowStarted") = False
            End If
        End If
    End If

    netIdle = (inflFetch = 0) And (inflXhr = 0)

    activityStable = (jsIdleDuration >= CDbl(minStableMs))

    ' Multiple armed signal types compose with AND.
    Dim sigGateOpen As Boolean
    sigGateOpen = (Not m_sigDomArmed Or m_sigDomSeen) And _
                  (Not m_sigNetArmed Or m_sigNetSeen) And _
                  (Not m_sigVisArmed Or m_sigVisSeen)

    If netIdle And activityStable Then
        If Not sigGateOpen Then
            ' A closed signal gate cannot start a confirmation window. The signal hit itself
            ' owns the reset; its observing poll may become the first qualifying sample.
            ctx("stableWindowStarted") = False
            ctx("lastStableWindowMs") = 0#
            EvaluateSpaIdleCondition = False
            Exit Function
        End If

        ' The first qualifying poll only establishes the sampled start of the confirmation
        ' window. This prevents a delayed first poll from inheriting unsampled WAIT-BEGIN time.
        If Not CBool(ctx("stableWindowStarted")) Then
            ctx("stableStart") = currentMs
            ctx("stableWindowStarted") = True
            ctx("lastStableWindowMs") = 0#
            EvaluateSpaIdleCondition = False
            Exit Function
        End If

        Dim stableWindowMs As Double
        stableWindowMs = currentMs - CDbl(ctx("stableStart"))
        If stableWindowMs < 0 Then stableWindowMs = 0
        ctx("lastStableWindowMs") = stableWindowMs

        If stableWindowMs >= CDbl(minStableMs) Then
            If m_debugMode Then
                Call socket_.LogEvent("Consensus reached (" & minStableMs & "ms window satisfied)", "", ">>> [BiDi SPA Stable]")
            End If
            
            If m_isRecording Then
                Dim successRelTime As String
                successRelTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"
                PushTimelineLine "[" & successRelTime & "] [SPA-STABLE] Consensus reached (minStableMs=" & minStableMs & ")"

                ' Render-evidence verdict for tracked responses; only SUSPECT reserves the one
                ' adjacent-wait hint. It does not change the successful result.
                EmitRenderEvidenceVerdict successRelTime
            End If
            
            EvaluateSpaIdleCondition = True ' Stability confirmed
        Else
            EvaluateSpaIdleCondition = False ' Cooling down...
        End If
    Else
        ctx("stableStart") = currentMs
        ctx("stableWindowStarted") = False
        ctx("lastStableWindowMs") = 0#
        EvaluateSpaIdleCondition = False
    End If
End Function

Private Function ExecuteCDPCommand(ByVal cdpMethod As String, _
                                   ByVal cdpParams As Dictionary, _
                                   Optional ByVal useSession As Boolean = True, _
                                   Optional ByVal Silent As Boolean = False, _
                                   Optional ByVal sessionIdOverride As String = "", _
                                   Optional ByVal countFailure As Boolean = True) As Object
    Dim res As New Dictionary
    res.Add "Ok", False: res.Add "Json", "": res.Add "Error", ""

    If socket_ Is Nothing Then
        res("Error") = "Socket object is not set."
        Set ExecuteCDPCommand = res: Exit Function
    End If

    If countFailure And m_consecutiveCdpFailures >= MAX_CONSECUTIVE_CDP_FAILURES Then
        Call PerformFatalReset
        If m_fatalResetDeferred Then
            res("Error") = "Fatal: CDP instability. Context reset is deferred until the active " & _
                           "exclusive capture finishes cleanup."
        Else
            res("Error") = "Fatal: CDP instability. Context state has been cleared."
        End If
        Set ExecuteCDPCommand = res
        Exit Function
    End If

    Dim params As New Dictionary
    params.Add "method", cdpMethod
    params.Add "params", EnsureDictionary(cdpParams)

    If useSession Then
        Dim sessionId As String
        If Len(sessionIdOverride) > 0 Then
            sessionId = sessionIdOverride
        Else
            Dim sessionErrNum As Long
            Dim sessionErrDesc As String
            On Error Resume Next
            sessionId = GetCdpSessionId()
            sessionErrNum = Err.Number
            sessionErrDesc = Err.description
            On Error GoTo 0

            If sessionErrNum <> 0 Then
                If countFailure And sessionErrNum <> ERR_MAIN_CONTEXT_LOST Then
                    m_consecutiveCdpFailures = m_consecutiveCdpFailures + 1
                End If
                res("Error") = "CDP session error: " & sessionErrDesc
                Set ExecuteCDPCommand = res
                Exit Function
            End If
        End If

        If sessionId <> "" Then
            params.Add "session", sessionId
        Else
            If countFailure Then m_consecutiveCdpFailures = m_consecutiveCdpFailures + 1
            res("Error") = "CDP session unavailable."
            Set ExecuteCDPCommand = res: Exit Function
        End If
    End If

    Dim strRes As String
    On Error Resume Next
    strRes = ExecuteBiDiCommand("goog:cdp.sendCommand", params, Silent)
    Dim cdpCallErr As Long: cdpCallErr = Err.Number
    Dim cdpCallDesc As String: cdpCallDesc = Err.description
    On Error GoTo 0
    
    If cdpCallErr <> 0 Then
        res("Error") = "Socket Error: " & cdpCallDesc
        If countFailure Then m_consecutiveCdpFailures = m_consecutiveCdpFailures + 1
        Set ExecuteCDPCommand = res: Exit Function
    End If

    Dim parsedCdpResponse As Object
    Dim cdpResponseError As String

    If Not IsCdpTransportResponseSuccess(strRes, parsedCdpResponse, cdpResponseError) Then
        res("Error") = cdpResponseError
        res("Json") = strRes
        If countFailure Then m_consecutiveCdpFailures = m_consecutiveCdpFailures + 1
        socket_.LogEvent "CDP Command FAILED: " & cdpMethod, strRes, "[CDP:ERR]"
    Else
        res("Ok") = True
        res("Json") = strRes
        If countFailure Then m_consecutiveCdpFailures = 0
        If m_debugMode And Not Silent Then
            socket_.LogEvent "CDP Command OK: " & cdpMethod, strRes, "[CDP:OK]"
        End If
    End If

    Set ExecuteCDPCommand = res
End Function

Private Function IsCdpTransportResponseSuccess( _
    ByVal jsonRaw As String, _
    ByRef parsedJson As Object, _
    ByRef errorText As String) As Boolean

    Set parsedJson = Nothing
    errorText = vbNullString

    On Error Resume Next
    Set parsedJson = WebJsonConverter.ParseJson(jsonRaw)
    On Error GoTo 0

    If parsedJson Is Nothing Then
        errorText = "CDP Error: response is not valid JSON."
        Exit Function
    End If

    If StrComp(TypeName(parsedJson), "Dictionary", vbBinaryCompare) <> 0 Then
        errorText = "CDP Error: response root is not a JSON object."
        Exit Function
    End If

    If parsedJson.Exists("error") Then
        Dim errType As String
        Dim errMsg As String

        errType = GetPathString(parsedJson, "error")
        errMsg = GetPathString(parsedJson, "message")

        errorText = "CDP Error"
        If Len(errType) > 0 Then errorText = errorText & ": [" & errType & "]"
        If Len(errMsg) > 0 Then errorText = errorText & " " & errMsg
        Exit Function
    End If

    IsCdpTransportResponseSuccess = True
End Function

Private Sub PerformFatalReset()
    ' Capture every volatile arm/capture state BEFORE any reset can clear it.
    Dim droppedArms As String
    droppedArms = BuildFatalResetDroppedArmsDesc()

    ' B4/N6: DoEvents may allow unrelated CDP work to trip the fatal threshold while download,
    ' file-dialog, new-context, or navigation-status capture owns class-level transaction state.
    ' Clearing that state here would corrupt the outer operation before its cleanup can inspect it.
    If Len(m_exclusiveCaptureOperationOwner) > 0 Then
        If Not m_fatalResetDeferred Then
            m_fatalResetDeferred = True
            m_fatalResetDeferredOwner = m_exclusiveCaptureOperationOwner
            m_fatalResetDeferredDroppedArms = droppedArms

            LogSignalLine "[FATAL-RESET] deferred=true" & _
                          " | owner=" & m_fatalResetDeferredOwner & _
                          " | droppedArms=" & droppedArms
            Debug.Print "BiDi Critical: Fatal Reset deferred until exclusive capture cleanup completes."
        End If
        Exit Sub
    End If

    LogSignalLine "[FATAL-RESET] deferred=false | droppedArms=" & droppedArms
    Debug.Print "BiDi Critical: Performing Fatal Reset due to protocol instability."
    ApplyFatalResetNow
End Sub

Private Sub ApplyDeferredFatalReset()
    If Not m_fatalResetDeferred Then Exit Sub
    If Len(m_exclusiveCaptureOperationOwner) > 0 Then Exit Sub

    Dim deferredOwner As String
    Dim deferredDroppedArms As String
    deferredOwner = m_fatalResetDeferredOwner
    deferredDroppedArms = m_fatalResetDeferredDroppedArms

    LogSignalLine "[FATAL-RESET] deferredApply=true" & _
                  " | owner=" & deferredOwner & _
                  " | droppedArms=" & deferredDroppedArms
    Debug.Print "BiDi Critical: Applying deferred Fatal Reset after exclusive capture cleanup."

    ApplyFatalResetNow
End Sub

Private Sub ApplyFatalResetNow()
    If m_bodyCollectorCleanupRequired Or Len(m_bodyCollectorId) > 0 Then
        Dim bodyCleanupFailure As String
        If Not ReleaseBodyDataCollectorBestEffort(bodyCleanupFailure) Then
            If m_debugMode Then Debug.Print "BiDi Warning: Fatal Reset could not confirm body collector cleanup. " & bodyCleanupFailure
        End If
        If m_bodyCaptureRequested Then
            m_bodyCaptureActive = False
            If Len(m_bodyCaptureUnavailableReason) = 0 Then m_bodyCaptureUnavailableReason = "fatal-reset"
        End If
    End If
    If m_requestBodyCollectorCleanupRequired Or Len(m_requestBodyCollectorId) > 0 Then
        Dim requestBodyCleanupFailure As String
        If Not ReleaseRequestBodyDataCollectorBestEffort(requestBodyCleanupFailure) Then
            If m_debugMode Then Debug.Print "BiDi Warning: Fatal Reset could not confirm request body collector cleanup. " & requestBodyCleanupFailure
        End If
        If m_requestBodyCaptureRequested Then
            m_requestBodyCaptureActive = False
            If Len(m_requestBodyCaptureUnavailableReason) = 0 Then m_requestBodyCaptureUnavailableReason = "fatal-reset"
        End If
    End If

    ResetVolatileContextState
    m_consecutiveCdpFailures = 0

    m_fatalResetDeferred = False
    m_fatalResetDeferredOwner = vbNullString
    m_fatalResetDeferredDroppedArms = vbNullString
End Sub

' Returns False when the protocol or JavaScript injection failed. Wait-loop callers must
' not raise for a single injection failure; missingProbeCount / 505 owns persistent failure.
Private Function StartSpaIdleProbe(Optional ByVal contextId As String = "") As Boolean
    Dim targetCtx As String
    If contextId <> "" Then targetCtx = contextId Else targetCtx = UpdateMainContextId(True, True)

    Dim targetRealm As String
    targetRealm = GetScriptRealmId(targetCtx, True, True)

    Dim p As New Dictionary
    p.Add "expression", GetProbeJs("inject")
    p.Add "target", BuildContextTarget(targetCtx, targetRealm)
    p.Add "awaitPromise", False

    Dim rawRes As String
    Dim validated As Object
    Dim injectErrNum As Long
    Dim injectErrDesc As String

    ' Transport failures retain their previous behavior and propagate. Only a returned BiDi
    ' protocol error or JavaScript exception is converted into a recorded probe miss.
    rawRes = ExecuteBiDiCommand("script.evaluate", p, True, _
                                allowContextRetarget:=(targetCtx = m_mainContextId))

    On Error GoTo InjectFailed
    Set validated = ValidateProtocolResponse(rawRes, "StartSpaIdleProbe")

    Dim injectHealth As Variant
    Assign injectHealth, GetPathValue(validated, "result.result.value")
    If VarType(injectHealth) <> vbBoolean Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:StartSpaIdleProbe", _
                  "Probe injection returned a non-Boolean health result."
    End If

    If Not CBool(injectHealth) Then
        StartSpaIdleProbe = False
        Exit Function
    End If

    MarkProbeFilterCurrent targetCtx
    MarkProbeKnownReadyForDocument targetCtx
    StartSpaIdleProbe = True
    Exit Function

InjectFailed:
    ' A swallowed response-level injection error otherwise reappears as an absorbed SPA timeout
    ' and misleads timeout tuning. Recording must not alter the wait control flow.
    injectErrNum = Err.Number
    injectErrDesc = Err.description
    Resume ProbeInjectionFailureCleanup

ProbeInjectionFailureCleanup:
    On Error Resume Next
    If m_debugMode Then
        Debug.Print "BiDi: [PROBE-INJECT-FAIL] ctx=" & Left$(targetCtx, 16) & _
                    "... Err " & injectErrNum & ": " & injectErrDesc
    End If
    PushTimelineLine "[" & Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & _
                     "s] [PROBE-INJECT-FAIL] " & injectErrNum & " " & injectErrDesc
    Err.Clear
    On Error GoTo 0
    StartSpaIdleProbe = False
End Function

Private Function FormatJavaScriptError(ByVal details As Object) As String
    ' Error formatting must never replace the JavaScript exception it is trying to describe.
    ' Treat every nested field as optional even when the remote end is expected to be spec-valid.
    On Error GoTo FormatFallback

    Dim msg As String
    msg = "JS Exception"

    If details Is Nothing Then
        FormatJavaScriptError = msg & ": (no exception details)"
        Exit Function
    End If

    If TypeName(details) <> "Dictionary" Then
        FormatJavaScriptError = msg & ": (unexpected details type: " & TypeName(details) & ")"
        Exit Function
    End If

    Dim textValue As String
    textValue = GetPathString(details, "text")
    If Len(textValue) > 0 Then
        msg = msg & ": " & textValue
    Else
        msg = msg & ": (text unavailable)"
    End If

    Dim lineValue As String
    Dim colValue As String
    lineValue = GetPathString(details, "lineNumber")
    colValue = GetPathString(details, "columnNumber")
    If Len(lineValue) > 0 Or Len(colValue) > 0 Then
        If Len(lineValue) = 0 Then lineValue = "?"
        If Len(colValue) = 0 Then colValue = "?"
        msg = msg & " [Line: " & lineValue & ", Col: " & colValue & "]"
    End If

    Dim exceptionObj As Object
    Set exceptionObj = GetPathObject(details, "exception")
    If Not exceptionObj Is Nothing Then
        If TypeName(exceptionObj) = "Dictionary" Then
            Dim descriptionValue As String
            descriptionValue = GetPathString(exceptionObj, "description")
            If Len(descriptionValue) > 0 Then
                msg = msg & vbCrLf & "Description: " & descriptionValue
            End If
        End If
    End If

    Dim stackTraceObj As Object
    Set stackTraceObj = GetPathObject(details, "stackTrace")
    If Not stackTraceObj Is Nothing Then
        If TypeName(stackTraceObj) = "Dictionary" Then
            Dim framesObj As Object
            Set framesObj = GetPathObject(stackTraceObj, "callFrames")

            If Not framesObj Is Nothing Then
                If TypeName(framesObj) = "Collection" Then
                    Dim stack As String
                    Dim i As Long
                    stack = "--- JS Stack Trace ---"

                    For i = 1 To framesObj.Count
                        Dim frameObj As Object
                        Set frameObj = Nothing
                        If IsObject(framesObj(i)) Then Set frameObj = framesObj(i)

                        If Not frameObj Is Nothing Then
                            If TypeName(frameObj) = "Dictionary" Then
                                Dim functionName As String
                                Dim frameUrl As String
                                Dim frameLine As String
                                Dim frameCol As String

                                functionName = GetPathString(frameObj, "functionName")
                                frameUrl = GetPathString(frameObj, "url")
                                frameLine = GetPathString(frameObj, "lineNumber")
                                frameCol = GetPathString(frameObj, "columnNumber")

                                If Len(functionName) = 0 Then functionName = "(anonymous)"
                                If Len(frameUrl) = 0 Then frameUrl = "(unknown)"
                                If Len(frameLine) = 0 Then frameLine = "?"
                                If Len(frameCol) = 0 Then frameCol = "?"

                                stack = stack & vbCrLf & "  at " & functionName & _
                                        " (" & frameUrl & ":" & frameLine & ":" & frameCol & ")"
                            End If
                        End If
                    Next i

                    If Len(stack) > Len("--- JS Stack Trace ---") Then
                        msg = msg & vbCrLf & stack
                    End If
                End If
            End If
        End If
    End If

    FormatJavaScriptError = msg
    Exit Function

FormatFallback:
    ' Never propagate a secondary formatter failure over the original JS exception.
    FormatJavaScriptError = "JS Exception: (error details could not be formatted safely)"
    Err.Clear
End Function

' Filter changes are pushed into an existing healthy probe on the next probe preparation;
' installed hooks read p.selectors dynamically, so they do not need to be rebuilt.
Public Sub AddIdleIgnoreSelector(ByVal cssSelector As String)
    If Len(Trim$(cssSelector)) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:AddIdleIgnoreSelector", "cssSelector is empty."
    End If

    If m_userIgnoreSelectors Is Nothing Then Set m_userIgnoreSelectors = New Collection
    m_userIgnoreSelectors.Add cssSelector
    BumpIdleFilterRevision
End Sub

' Network hooks read p.ignoreNetwork dynamically for the same reason.
Public Sub AddIdleIgnoreNetworkPattern(ByVal urlPattern As String)
    If Len(Trim$(urlPattern)) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:AddIdleIgnoreNetworkPattern", "urlPattern is empty."
    End If

    If m_userIgnoreNetworkPatterns Is Nothing Then Set m_userIgnoreNetworkPatterns = New Collection
    m_userIgnoreNetworkPatterns.Add urlPattern
    BumpIdleFilterRevision
End Sub

' Ready-to-paste AddIdleIgnoreNetworkPattern line for one pending URL shown at CONSENSUS HALT.
' The pattern is a literal part of the same raw URL that the probe matches. The "?" is kept so
' that /poll? does not also match /polls/list. Returns "" when the pattern would be too broad.
Private Function IdleIgnoreCodeLine(ByVal pendingUrl As String) As String
    Dim pat As String, cutPos As Long, hasQuery As Boolean
    pat = Trim$(pendingUrl)
    cutPos = InStr(1, pat, "#", vbBinaryCompare)
    If cutPos > 0 Then pat = Left$(pat, cutPos - 1)
    cutPos = InStr(1, pat, "?", vbBinaryCompare)
    If cutPos > 0 Then
        pat = Left$(pat, cutPos - 1)
        hasQuery = True
    End If

    cutPos = InStr(1, pat, "://", vbBinaryCompare)
    If cutPos > 0 Then
        pat = Mid$(pat, cutPos + 3)
        cutPos = InStr(1, pat, "/", vbBinaryCompare)
        If cutPos = 0 Then Exit Function
        If Len(pat) - cutPos < 2 Then Exit Function
    ElseIf Len(pat) < 6 Then
        Exit Function
    End If

    If hasQuery Then pat = pat & "?"
    IdleIgnoreCodeLine = "bidi.AddIdleIgnoreNetworkPattern """ & Replace(pat, """", """""") & """"
End Function

' Clear removes user additions; built-in defaults are restored on the next probe preparation.
Public Sub ClearIdleFilters()
    Set m_userIgnoreSelectors = Nothing
    Set m_userIgnoreNetworkPatterns = Nothing
    BumpIdleFilterRevision
End Sub

' Filter revisions are wrapper-wide, while each browsing context owns a separate probe.
' Track the revision applied to every context so updating one tab cannot mark another current.
Private Sub BumpIdleFilterRevision()
    If m_idleFilterRevision = 2147483647 Then
        m_idleFilterRevision = 1
        Set m_probeFilterRevisions = New Dictionary
    Else
        m_idleFilterRevision = m_idleFilterRevision + 1
    End If
End Sub

Private Function IsProbeFilterCurrent(ByVal contextId As String) As Boolean
    If m_probeFilterRevisions Is Nothing Then Set m_probeFilterRevisions = New Dictionary
    If Not m_probeFilterRevisions.Exists(contextId) Then Exit Function
    IsProbeFilterCurrent = (CLng(m_probeFilterRevisions(contextId)) = m_idleFilterRevision)
End Function

Private Sub MarkProbeFilterCurrent(ByVal contextId As String)
    If Len(contextId) = 0 Then Exit Sub
    If m_probeFilterRevisions Is Nothing Then Set m_probeFilterRevisions = New Dictionary
    m_probeFilterRevisions(contextId) = m_idleFilterRevision
End Sub

Private Function IsProbeKnownReadyForDocument(ByVal contextId As String) As Boolean
    If Len(contextId) = 0 Then Exit Function
    If m_probeKnownReadyContexts Is Nothing Then Set m_probeKnownReadyContexts = New Dictionary
    IsProbeKnownReadyForDocument = m_probeKnownReadyContexts.Exists(contextId)
End Function

Private Sub MarkProbeKnownReadyForDocument(ByVal contextId As String)
    If Len(contextId) = 0 Then Exit Sub
    If m_probeKnownReadyContexts Is Nothing Then Set m_probeKnownReadyContexts = New Dictionary
    m_probeKnownReadyContexts(contextId) = True
End Sub

' Update only the mutable arrays. Existing healthy Fetch/XHR/DOM hooks remain unchanged.
Private Function PushIdleFiltersToProbe(ByVal contextId As String) As Boolean
    On Error GoTo PushFailed

    Dim js As String
    js = "var p=window.__vbaIdleProbe;if(!p||p.version!==" & SPA_PROBE_VERSION & ")return false;" & _
         "p.selectors=" & MergeToJsArray(DEFAULT_IGNORE_SELECTORS, m_userIgnoreSelectors) & ";" & _
         "p.ignoreNetwork=" & MergeToJsArray(DEFAULT_IGNORE_NETWORK, m_userIgnoreNetworkPatterns) & ";" & _
         "if(!(p.invalidSelectors instanceof Set))p.invalidSelectors=new Set();else p.invalidSelectors.clear();" & _
         "return true;"

    Dim strRes As String
    strRes = CallScript(js, Nothing, contextId, False, False, 10000, _
                        Silent:=True, allowAmbiguousRetry:=True)

    Dim result As Variant
    result = GetCleanResult(strRes)
    If Not IsEmpty(result) Then PushIdleFiltersToProbe = CBool(result)
    If PushIdleFiltersToProbe Then MarkProbeFilterCurrent contextId
    Exit Function

PushFailed:
    PushIdleFiltersToProbe = False
End Function

Private Function MergeToJsArray(ByVal defaultItems As String, ByVal userItems As Collection) As String
    Dim items As New Collection
    Dim dArr() As String: dArr = Split(defaultItems, ",")
    Dim i As Long
    
    For i = LBound(dArr) To UBound(dArr)
        items.Add Trim(dArr(i))
    Next i
    
    If Not userItems Is Nothing Then
        Dim v As Variant
        For Each v In userItems
            items.Add CStr(v)
        Next v
    End If
    Dim result As String: result = "["
    For i = 1 To items.Count
        result = result & JsStringLiteral(CStr(items(i)))
        If i < items.Count Then result = result & ","
    Next i
    result = result & "]"
    
    MergeToJsArray = result
End Function

' 608/604/600/601/517 mean dispatch outcome is unknown. 608 specifically means the
' browser response arrived but exceeded the receive cap and was discarded. Promise.race does
' not cancel the losing browser task, so state-changing actions must not replay.
Private Function IsAmbiguousOutcome(ByVal errNum As Long) As Boolean
    Select Case errNum
        Case 608, 604, 601, 600, 517
            IsAmbiguousOutcome = True
    End Select
End Function

Private Function IsAmbiguousDispatchFailure(ByVal errNum As Long, _
                                            ByVal errSrc As String, _
                                            ByVal errDesc As String) As Boolean
    If IsAmbiguousOutcome(errNum) Then
        IsAmbiguousDispatchFailure = True
        Exit Function
    End If

    If errNum <> ERR_BIDI_PROTOCOL Then Exit Function

    If StrComp(errSrc, "BiDi:ExecuteBiDiCommand", vbTextCompare) = 0 And _
       InStr(1, errDesc, "Environment desync (Context Lost)", vbTextCompare) > 0 Then
        IsAmbiguousDispatchFailure = True
        Exit Function
    End If

    Dim d As String: d = LCase$(errDesc)
    If InStr(d, "inspected target navigated or closed") > 0 Or _
       InStr(d, "execution context was destroyed") > 0 Or _
       (InStr(d, "context") > 0 And _
        (InStr(d, "not found") > 0 Or InStr(d, "cannot find") > 0 Or _
         InStr(d, "destroyed") > 0 Or InStr(d, "closed") > 0)) Then
        IsAmbiguousDispatchFailure = True
    End If
End Function

' Automatic navigation retry covers selected Chromium network failures only.
' net::ERR_TIMED_OUT is intentionally excluded because the request may already have reached
' the server; automatically re-sending the navigation would create an ambiguous duplicate.
Private Function IsRetryableNavFailure(ByVal errDesc As String) As Boolean
    Dim d As String: d = LCase$(errDesc)
    Dim codes As Variant
    codes = Array("connection_reset", "connection_closed", "connection_aborted", _
                  "connection_refused", "connection_failed", "connection_timed_out", _
                  "empty_response", "socket_not_connected", _
                  "address_unreachable", "network_changed")
    Dim i As Long
    For i = LBound(codes) To UBound(codes)
        If InStr(d, "net::err_" & codes(i)) > 0 Then
            IsRetryableNavFailure = True
            Exit Function
        End If
    Next i
End Function

' Non-idempotent actions may duplicate user-visible or server-visible state.
Private Function IsNonIdempotentActionKey(ByVal key As String) As Boolean
    Select Case LCase$(key)
        Case "click", "focus_click", "input", "input_keys", "select", "select_text"
            IsNonIdempotentActionKey = True
    End Select
End Function

' A surviving lazy_scroll can reset page geometry while its retry is still measuring
' scrollHeight, causing an early stable decision and incomplete collection.
Private Function IsUnsafeToOverlapActionKey(ByVal key As String) As Boolean
    IsUnsafeToOverlapActionKey = (LCase$(key) = "lazy_scroll")
End Function

Private Function IsUnsafeToRetryAfterAmbiguousOutcome(ByVal key As String) As Boolean
    IsUnsafeToRetryAfterAmbiguousOutcome = _
        IsNonIdempotentActionKey(key) Or IsUnsafeToOverlapActionKey(key)
End Function

' Input types that take a value instead of typed text (shared by input and input_keys).
' A value the browser does not accept is rolled back before any event fires. After the events
' the page's own value is left as is, and a mismatch is reported instead of a false success.
' The prototype setter lets React see the change.
Private Function ValueInputJs() As String
    Dim js As String
    js = "const setValueType=async(t,x)=>{if(t.tagName!=='INPUT'||!/^(date|month|week|time|datetime-local|range|color)$/.test(t.type))return false;"
    js = js & "const o=t.value,w=z=>Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set.call(t,z);"
    js = js & "const ck=back=>{const g=t.value;if(g.toLowerCase()===String(x).toLowerCase())return;if(back)w(o);throw new Error('INPUT_VALUE_REJECTED: '+g);};"
    js = js & "if(window.__vbaIdleProbe)window.__vbaIdleProbe.lastMutationTs=performance.now();w(x);ck(true);"
    js = js & "for(const n of ['input','change'])t.dispatchEvent(new Event(n,{bubbles:true}));"
    js = js & "await new Promise(r=>setTimeout(r,40));hb();if(t.isConnected)ck(false);return true;};"
    ValueInputJs = js
End Function

Private Function GetActionJs(ByVal actionType As String) As String
    Dim js As String: js = ""
    
    Dim rp As String
    rp = "if(window.__vbaIdleProbe) window.__vbaIdleProbe.lastMutationTs = performance.now(); "
    
    Select Case LCase(actionType)
        Case "click", "focus_click"
            js = js & "try { const e=arguments[0]; if(!e||!e.isConnected)throw new Error('STALE_ELEMENT'); "
            js = js & "e.scrollIntoView({block:'center'}); e.focus(); if(!e.isConnected)throw new Error('STALE_ELEMENT'); "
            js = js & rp & "e.click(); "
            If LCase(actionType) = "focus_click" Then
                ' Native keys must land after the existing text; keep a selection made by the page.
                js = js & "try{const g=getSelection();if(g&&g.modify&&!g.toString())g.modify('move','forward','documentboundary');}catch(_){} "
            End If
            js = js & "return true; } catch(err) { throw err; }"
                 
        Case "input"
            js = js & "try{let e=arguments[0],v=arguments[1];"
            js = js & "const da=()=>{let a=document.activeElement;while(a&&a.shadowRoot&&a.shadowRoot.activeElement){a=a.shadowRoot.activeElement;}return a;};"
            ' Text-like input types that support the selection API (search included).
            js = js & "const isTextTarget=(a)=>!!(a&&a.isConnected&&!a.disabled&&!a.readOnly&&(a.tagName==='TEXTAREA'||(a.tagName==='INPUT'&&/^(text|search|url|tel)?$/.test(a.type||''))));"
            js = js & "if(!e||!e.isConnected)throw new Error('STALE_ELEMENT_PRE_INPUT');"
            js = js & "e.scrollIntoView({block:'center',inline:'center'});if(!e.isConnected)throw new Error('STALE_ELEMENT_PRE_INPUT');"
            js = js & "if(e.matches(':disabled'))throw new Error('INPUT_NOT_EDITABLE');e.click();e.focus();"
            js = js & "let target=null,prev=null,stable=0;"
            js = js & "for(let t=performance.now();performance.now()-t<3000;){hb();let a=da();"
            js = js & "if(isTextTarget(a)||(a===e&&a.tagName==='INPUT'&&!a.disabled&&!a.readOnly)){if(a===prev){stable++;}else{prev=a;stable=1;}if(stable>=3){target=a;break;}}else{prev=null;stable=0;}"
            js = js & "await new Promise(r=>setTimeout(r,20));}"
            js = js & "if(!target)throw new Error('ACTIVE_INPUT_NOT_STABLE');"
            js = js & "if(!target.isConnected)throw new Error('STALE_ACTIVE_INPUT');"
            js = js & ValueInputJs() & "if(await setValueType(target,v))return true;"
            js = js & "target.focus();if(target.select)target.select();"
            js = js & rp
            js = js & "const s=document.execCommand('insertText',false,v);"
            js = js & "if(!s){target.value='';target.value=v;target.dispatchEvent(new Event('input',{bubbles:true}));target.dispatchEvent(new Event('change',{bubbles:true}));}"
            js = js & "await new Promise(r=>setTimeout(r,40));hb();"
            js = js & "if(!target.isConnected)throw new Error('BULK_INPUT_TARGET_DISCONNECTED');"
            js = js & "if(String(target.value||'')!==String(v))throw new Error('BULK_INPUT_VALUE_MISMATCH');"
            js = js & "return true;}catch(err){throw err;}"

        Case "select"
            js = js & "try { const s=arguments[0],v=arguments[1]; if(!s||!s.isConnected)throw new Error('STALE_ELEMENT'); "
            js = js & "s.scrollIntoView({block:'center',inline:'center'}); s.focus(); if(!s.isConnected)throw new Error('STALE_ELEMENT'); " & rp & "const f=Array.from(s.options).some(o=>o.value===String(v)); if(!f)throw new Error('Option value not found: '+v); s.value=v; "
            js = js & "s.dispatchEvent(new Event('input',{bubbles:true})); s.dispatchEvent(new Event('change',{bubbles:true})); s.blur(); return true;} catch(err){throw err;}"

        Case "select_text"
            js = js & "try { const s=arguments[0],t=arguments[1],n=(str)=>str.replace(/[\s\u00A0]+/g,' ').trim(); if(!s||!s.isConnected)throw new Error('STALE_ELEMENT'); let f=false; const target=n(t); "
            js = js & "for(let i=0;i<s.options.length;i++){if(n(s.options[i].text)===target){s.selectedIndex=i;f=true;break;}} "
            js = js & "if(!f)throw new Error('Option text not found: '+t); s.scrollIntoView({block:'center'}); s.focus(); if(!s.isConnected)throw new Error('STALE_ELEMENT'); " & rp
            js = js & "s.dispatchEvent(new Event('input',{bubbles:true})); s.dispatchEvent(new Event('change',{bubbles:true})); s.blur(); return true;} catch(err){throw err;}"

        Case "get_raw_text"
            js = js & "const e=arguments[0]; if(!e||!e.isConnected)throw new Error('Element is no longer connected.'); "
            js = js & "return(e.textContent||'').replace(/\xA0/g,' ');"

        Case "get_text"
            ' Displayed text, following the rules of WebDriver Get Element Text (SeleniumVBA GetText).
            ' L = lines, P = nbsp marker for preserved spaces, cs = style cache, clip = cut off by overflow.
            js = js & "const e=arguments[0];if(!e||!e.isConnected)throw new Error('Element is no longer connected.');const L=[''],P=String.fromCharCode(160);"
            js = js & "const vis=n=>{if(/^(NOSCRIPT|SCRIPT|STYLE|TEMPLATE)$/.test(n.tagName))return false;if(/^OPT(ION|GROUP)$/.test(n.tagName)){const s=n.closest('select');if(s)n=s;}"
            js = js & "return n.checkVisibility({opacityProperty:true,visibilityProperty:true});};"
            js = js & "const C=new WeakMap(),cs=n=>{let c=C.get(n);if(!c){const g=getComputedStyle(n);c={d:g.display,w:g.whiteSpace||'normal',t:g.textTransform,p:g.position,x:g.overflowX,y:g.overflowY};C.set(n,c);}return c;};"
            js = js & "const up=n=>n.parentElement||(n.getRootNode()||{}).host||null;const sz=n=>{const r=n.getBoundingClientRect();return r.width>0&&r.height>0;};"
            js = js & "const off=n=>{const r=n.getBoundingClientRect();if(r.right+scrollX<=0&&r.width>0||r.bottom+scrollY<=0&&r.height>0)return true;let p=cs(n).p;"
            js = js & "for(let a=up(n);a&&a!==document.body&&a!==document.documentElement&&p!=='fixed';a=up(a)){const c=cs(a);if(p==='absolute'&&c.p==='static')continue;p=c.p;if(c.d==='inline'||c.d==='contents'||(c.x==='visible'&&c.y==='visible'))continue;"
            js = js & "const q=a.getBoundingClientRect();if(q.width<=0||q.height<=0)return true;"
            js = js & "if(c.x==='hidden'&&(r.left>=q.right||r.right<=q.left)||c.y==='hidden'&&(r.top>=q.bottom||r.bottom<=q.top))return true;}return false;};"
            js = js & "const K=new WeakMap(),clip=n=>{if(K.has(n))return K.get(n);let v=false;const c=cs(n);if(c.d!=='contents'){if(c.d!=='inline'&&(c.x!=='visible'||c.y!=='visible')&&!sz(n))v=true;else v=off(n)&&Array.from(n.children).every(k=>clip(k)||!sz(k));}K.set(n,v);return v;};"
            js = js & "const walk=(n,ok,ws,tt)=>{if(n.nodeType===3){if(!ok)return;let t=n.nodeValue.replace(/[\u200b\u200e\u200f]/g,'').replace(/\r\n?/g,'\n');"
            js = js & "if(ws==='normal'||ws==='nowrap')t=t.replace(/\n/g,' ');"
            js = js & "t=/^(pre|pre-wrap|break-spaces)$/.test(ws)?t.replace(/[ \f\t\v\u2028\u2029]/g,P):t.replace(/[ \f\t\v\u2028\u2029]+/g,' ');"
            js = js & "if(tt==='uppercase')t=t.toUpperCase();else if(tt==='lowercase')t=t.toLowerCase();else if(tt==='capitalize')t=t.replace(/(^|[^\p{L}\p{N}_'])(\p{L})/gu,(m,a,b)=>a+b.toUpperCase());"
            js = js & "let k=L.length-1;if(L[k].endsWith(' ')&&t.startsWith(' '))t=t.slice(1);L[k]+=t;return;}if(n.nodeType!==1)return;if(n.tagName==='BR'){L.push('');return;}"
            js = js & "const c=cs(n),d=c.d,td=n.tagName==='TD'||d==='table-cell';"
            js = js & "const blk=n.tagName!=='TD'&&!/^(inline|inline-block|inline-table|none|table-cell|table-column|table-column-group)$/.test(d);if(blk&&/\S/.test(L[L.length-1]))L.push('');"
            js = js & "const s=vis(n)&&!clip(n),w=c.w;const q=n.shadowRoot?n.shadowRoot.childNodes:(n.tagName==='SLOT'&&n.assignedNodes().length?n.assignedNodes():n.childNodes);"
            js = js & "for(const x of q)walk(x,s,w,c.t);const z=L[L.length-1];if(td&&z&&!z.endsWith(' '))L[L.length-1]+=' ';if(blk&&/\S/.test(z))L.push('');};walk(e,false,'normal','none');"
            js = js & "const tr=s=>s.replace(/^[^\S\xa0]+|[^\S\xa0]+$/g,'');return tr(L.map(tr).join('\n')).replace(/\xa0/g,' ');"

        Case "get_attribute"
            js = js & "const e=arguments[0],n=arguments[1]; if(!e||!e.isConnected)throw new Error('Element is no longer connected.'); "
            js = js & "return e.getAttribute(n);"

        Case "get_property"
            js = js & "const e=arguments[0],n=arguments[1]; if(!e||!e.isConnected)throw new Error('Element is no longer connected.'); "
            js = js & "const v=e[n]; if(v===undefined)throw new Error('Property is undefined: '+n); "
            js = js & "if(v===null||typeof v==='string'||typeof v==='boolean'||typeof v==='number')return v; "
            js = js & "throw new Error('Property is not a supported scalar value: '+n);"

        Case "get_outer_html"
            js = js & "const e=arguments[0]; if(!e||!e.isConnected)throw new Error('Element is no longer connected.'); "
            js = js & "return e.outerHTML;"

        Case "visibility_check"
            js = js & "const e=arguments[0]; if(!e||!e.isConnected)return false; const s=window.getComputedStyle(e),r=e.getBoundingClientRect(); "
            js = js & "return(s.display!=='none'&&s.visibility!=='hidden'&&parseFloat(s.opacity||'1')>0&&(r.width>0||r.height>0||e.getClientRects().length>0));"
   
        Case "input_keys"

            js = js & "try{let e=arguments[0],v=arguments[1];const da=()=>{let a=document.activeElement;while(a&&a.shadowRoot&&a.shadowRoot.activeElement){a=a.shadowRoot.activeElement;}return a;};"
            ' Text-like input types that support the selection API (search included).
            js = js & "const isTextTarget=(a)=>!!(a&&a.isConnected&&typeof a.selectionStart==='number'&&(a.tagName==='TEXTAREA'||(a.tagName==='INPUT'&&/^(text|search|url|tel)?$/.test(a.type||''))));"
            js = js & "if(!e||!e.isConnected)throw new Error('STALE_ELEMENT_PRE_INPUT');e.scrollIntoView({block:'center',inline:'center'});if(!e.isConnected)throw new Error('STALE_ELEMENT_PRE_INPUT');if(e.matches(':disabled'))throw new Error('INPUT_NOT_EDITABLE');e.click();e.focus();"
            js = js & "if(!e.isConnected)throw new Error('STALE_ELEMENT_PRE_INPUT');let prev=null,stb=0;for(let t=performance.now();performance.now()-t<3000;){hb();let a=da();"
            js = js & "if((isTextTarget(a)||(a===e&&a.tagName==='INPUT'))&&!a.disabled&&!a.readOnly){if(a===prev){stb++;if(stb>=2){e=a;break;}}else{prev=a;stb=1;}}else{prev=null;stb=0;}await new Promise(r=>setTimeout(r,15));}"
            js = js & "if(!e||!e.isConnected)throw new Error('STALE_ELEMENT_PRE_INPUT');if(e.disabled||e.readOnly)throw new Error('INPUT_NOT_EDITABLE');"
            js = js & ValueInputJs() & "if(await setValueType(e,v))return true;"
            js = js & "(e.select?e.select():document.execCommand('selectAll'));await new Promise(r=>setTimeout(r,80));document.execCommand('delete');await new Promise(r=>setTimeout(r,80));"
            js = js & "if(!e.isConnected)throw new Error('INPUT_TARGET_CHANGED_DURING_KEYS');if(e.value){if(e.select)e.select();document.execCommand('forwardDelete');await new Promise(r=>setTimeout(r,80));}if(!e.isConnected)throw new Error('INPUT_TARGET_CHANGED_DURING_KEYS');"
            js = js & "if(e.value){e.value='';e.dispatchEvent(new Event('input',{bubbles:true}));await new Promise(r=>setTimeout(r,80));}if(!e.isConnected)throw new Error('INPUT_TARGET_CHANGED_DURING_KEYS');" & rp & "await new Promise(r=>setTimeout(r,40));"
            js = js & "for(let c of v){hb();if(!e||!e.isConnected)throw new Error('INPUT_TARGET_CHANGED_DURING_KEYS');let s=(typeof e.selectionStart==='number'?e.selectionStart:0);document.execCommand('insertText',false,c);for(let k=0;k<80;k++){let a=da();if(a&&a!==e&&isTextTarget(a))e=a;if(!e||!e.isConnected)throw new Error('INPUT_TARGET_CHANGED_DURING_KEYS');if(da()===e&&(typeof e.selectionStart!=='number'||e.selectionStart>=s+1))break;await new Promise(r=>setTimeout(r,10));}}"
            js = js & "if(!e||!e.isConnected)throw new Error('INPUT_TARGET_CHANGED_DURING_KEYS');if(v.length>0&&(!e.value||e.value.length<v.length))throw new Error('Wiz Input Validation Failed: '+e.value);return true;}catch(err){throw err;}"

        Case "autoclicker"
            ' AutoClickers share one generation registry keyed by the browser guard key.
            ' Shadow mode: per-root XPath matcher (mt); observes every open ShadowRoot and polls
            ' every 100 ms until timeout so late attachShadow calls are seen (opt-in cost).
            js = js & "function(){const k={{KEY}},m={{MODE}},p={{LOCATOR}},t={{TIMEOUT}},g={{GENERATION}},en={{ENABLED}};"
            js = js & "const rk='__seleniumvba_bidi_autoclicker_v41',bag=globalThis[rk]||(globalThis[rk]=Object.create(null));"
            js = js & "const q=bag[k];if(q&&Number(q.g)>=g)return;"
            js = js & "if(q){q.cancelled=true;try{if(q.o)q.o.disconnect()}catch(_){ }try{for(const z of(q.os||[]))z.disconnect()}catch(_){ }try{if(q.tm)clearTimeout(q.tm)}catch(_){ }try{if(q.poll)clearInterval(q.poll)}catch(_){ }}"
            js = js & "const s={g:g,cancelled:!en,os:[],tm:0,poll:0};bag[k]=s;if(!en)return;const own=()=>bag[k]===s&&!s.cancelled;"
            js = js & "const stop=()=>{s.cancelled=true;try{for(const z of s.os)z.disconnect()}catch(_){ }try{if(s.tm)clearTimeout(s.tm)}catch(_){ }try{if(s.poll)clearInterval(s.poll)}catch(_){ }};"
            js = js & "const ev=(x,c)=>{const n=document.evaluate(x,c,null,9,null).singleNodeValue;return n&&n.nodeType===1?n:null};const mt=(r,x)=>{try{if(r.nodeType===9)return ev(x,r);if(r.nodeType===11){const f=r.firstChild;return f?ev('..'+x,f):null}return ev('.'+x,r)}catch(_){return null}};const fd=(r,x)=>{let n=mt(r,String(x));if(n)return n;let a=[];try{a=r.querySelectorAll('*')}catch(_){return null}for(const c of a){if(c.shadowRoot){n=fd(c.shadowRoot,x);if(n)return n}}return null};"
            js = js & "const find=()=>{if(m==='xpath'){try{return document.evaluate(p,document,null,9,null).singleNodeValue}catch(_){return null}}if(!Array.isArray(p)||p.length===0)return null;let e=document;for(const x of p){e=fd(e.shadowRoot||e,x);if(!e)return null}return e};"
            js = js & "const f=()=>{if(!own())return 0;const e=find();if(e&&e.isConnected&&(e.offsetWidth>0||e.offsetHeight>0||e.getClientRects().length>0)){e.click();console.log('BiDi-AutoClicker: Target clicked');return 1}return 0};"
            js = js & "const seen=new WeakSet();let scan=null;const watch=r=>{if(!own()||!r||seen.has(r))return;seen.add(r);const o=new MutationObserver(()=>{if(!own()){stop();return}if(m==='shadow')scan(document);if(f())stop()});s.os.push(o);try{o.observe(r,{childList:1,subtree:1,attributes:1})}catch(_){ }};"
            js = js & "scan=r=>{if(!own()||!r)return;watch(r);let a=[];try{a=r.querySelectorAll('*')}catch(_){return}for(const c of a){if(c.shadowRoot)scan(c.shadowRoot)}};"
            js = js & "setTimeout(()=>{if(!own())return;if(f()){stop();return}watch(document);if(m==='shadow'){scan(document);s.poll=setInterval(()=>{if(!own()){stop();return}scan(document);if(f())stop()},100)}s.tm=setTimeout(()=>{if(own())stop()},t)},0);}"

        Case "lazy_scroll"
            js = js & "try{const tout=arguments[0],poll=arguments[1],start=performance.now();"
            js = js & "const se=document.scrollingElement||document.documentElement||document.body;"
            js = js & "let lastH=se.scrollHeight,stable=0;"
            js = js & "while(performance.now()-start<tout){hb();"
            js = js & "se.scrollTo(0,se.scrollHeight);"      ' cross the lazy-load trigger line
            js = js & "await new Promise(r=>setTimeout(r,poll));"  ' let fetch -> DOM settle
            js = js & "let curH=se.scrollHeight;"
            js = js & "if(curH===lastH){stable++;if(stable>=2)break;}else{lastH=curH;stable=0;}}"
            js = js & "const elapsed=Math.max(0,Math.round(performance.now()-start)),ok=(stable>=2);"
            js = js & "window.__vbaLazyScrollDiag={stable:ok,lastHeight:lastH,elapsedMs:elapsed};"
            js = js & "se.scrollTo(0,0);return ok;}catch(err){throw err;}"  ' reset geometry

    End Select
    GetActionJs = js
End Function

' JS AUTHORING CONTRACT
' Long CallScript tasks must yield with await and call hb() inside loops. Never use a
' synchronous blocking loop: it blocks the browser event loop and prevents a BiDi response.
' VBA cannot forcibly terminate such browser-side JavaScript.
Public Function CallScript(ByVal js As String, _
                           Optional ByVal args As Collection = Nothing, _
                           Optional ByVal contextId As String = "", _
                           Optional ByVal awaitPromise As Boolean = False, _
                           Optional ByVal forceRealmTarget As Boolean = False, _
                           Optional ByVal safetyTimeoutMs As Long = 10000, _
                           Optional ByVal Silent As Boolean = False, _
                           Optional ByVal allowAmbiguousRetry As Boolean = False) As String
    
    Dim params As New Dictionary, targetDic As New Dictionary
    If args Is Nothing Then Set args = New Collection
    Dim resolvedCtx As String: resolvedCtx = ResolveTargetContext(contextId)
    
    If resolvedCtx = "" Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:CallScript", _
                  "Internal context-resolution invariant failed: ResolveTargetContext returned an empty context id."
    End If

    Dim vSafetyTimeoutMs As Long
    vSafetyTimeoutMs = SanitizeMs(safetyTimeoutMs, "safetyTimeoutMs", 10000)
    Dim finalJs As String: finalJs = WrapInSafetyShell(js, vSafetyTimeoutMs)

    ' Strict realm contract: forceRealmTarget=True must never fall back to context, because
    ' the caller explicitly requires realm-scoped execution. BuildContextTarget is the
    ' best-effort counterpart used by infrastructure scripts such as the SPA probe.
    If forceRealmTarget Then
        Dim realmId As String
        realmId = GetScriptRealmId(resolvedCtx, False, Silent)
        If Len(realmId) = 0 Then
            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:CallScript", _
                      "forceRealmTarget=True was requested, but no realm could be resolved."
        End If
        targetDic.Add "realm", realmId
    ElseIf IsRealmRoutedContext(resolvedCtx) Then
        targetDic.Add "realm", RequireRoutedRealmId(resolvedCtx, "CallScript")
    Else
        targetDic.Add "context", resolvedCtx
    End If
    
    params.Add "functionDeclaration", finalJs
    params.Add "arguments", args
    params.Add "target", targetDic
    ' CallScript always awaits the Safety Shell promise; otherwise BiDi returns a Promise
    ' object instead of the resolved envelope. Use PostScript for send-only execution.
    params.Add "awaitPromise", True
    
    Dim rawRes As String: rawRes = ExecuteBiDiCommand("script.callFunction", params, Silent, allowAmbiguousRetry, _
                                allowContextRetarget:=(resolvedCtx = m_mainContextId), _
                                commandTimeoutMs:=ResolveTransportTimeout(vSafetyTimeoutMs))
    Dim json As Object: Set json = ValidateProtocolResponse(rawRes, "script.callFunction")
    Dim procObj As Object: Set procObj = UnwrapSafetyShell(json, "script.callFunction")
    ' ParseJson turns \n into CRLF; restore \n so the next parse does not add another CR.
    CallScript = Replace(WebJsonConverter.ConvertToJson(procObj), "\r\n", "\n")
End Function

' Browser-side operation deadlines and VBA-side response-correlation ownership are different
' budgets. The operation may legitimately be configured up to 600s, while SendAndReceive uses
' short receive slices plus guarded Office yields. The correlation cap still bounds command-ID
' ownership independently. A correlation timeout is ambiguous and the browser task may survive.
Private Function ResolveTransportTimeout(ByVal operationTimeoutMs As Long) As Long
    Dim candidate As Double
    candidate = CDbl(operationTimeoutMs) + CDbl(COMMAND_CORRELATION_TIMEOUT_MARGIN_MS)

    If candidate < DEFAULT_COMMAND_TIMEOUT_MS Then candidate = DEFAULT_COMMAND_TIMEOUT_MS
    If candidate > socket_.MaxCommandCorrelationWaitMs Then candidate = socket_.MaxCommandCorrelationWaitMs

    ResolveTransportTimeout = CLng(candidate)
End Function

Private Function ResolveNavigationTransportTimeout(ByVal maxTimeoutMs As Long) As Long
    Dim candidate As Long
    candidate = ResolveTransportTimeout(maxTimeoutMs)
    If candidate < NAVIGATION_INTERACTIVE_TRANSPORT_FLOOR_MS Then
        candidate = NAVIGATION_INTERACTIVE_TRANSPORT_FLOOR_MS
    End If
    If candidate > socket_.MaxCommandCorrelationWaitMs Then
        candidate = socket_.MaxCommandCorrelationWaitMs
    End If
    ResolveNavigationTransportTimeout = candidate
End Function

Private Function IsTimeout(ByVal startTicks As Currency, ByVal timeoutMs As Double) As Boolean
    If timeoutMs <= 0 Then Exit Function
    IsTimeout = socket_.elapsedMs(startTicks) > timeoutMs
End Function

' Remaining wall-clock budget for MasterWaitEngine-owned commands. Zero means the logical
' wait deadline has been reached and no further response-correlated command may be started.
Private Function RemainingWaitBudgetMs(ByVal startTicks As Currency, ByVal timeoutMs As Long) As Long
    If timeoutMs <= 0 Then Exit Function

    Dim remaining As Double
    remaining = CDbl(timeoutMs) - socket_.elapsedMs(startTicks)
    If remaining <= 0# Then Exit Function

    If remaining < 1# Then
        RemainingWaitBudgetMs = 1
    Else
        RemainingWaitBudgetMs = CLng(Fix(remaining))
    End If
End Function

' Remaining budget of the active wait segment (m_commandDeadlineMs). Zero when exhausted.
Private Function RemainingCommandBudgetMs() As Long
    If m_commandDeadlineMs <= 0# Then Exit Function

    Dim remaining As Double
    remaining = m_commandDeadlineMs - socket_.nowMs()
    If remaining <= 0# Then Exit Function

    If remaining < 1# Then
        RemainingCommandBudgetMs = 1
    ElseIf remaining >= 2147483647# Then
        RemainingCommandBudgetMs = 2147483647
    Else
        RemainingCommandBudgetMs = CLng(Fix(remaining))
    End If
End Function

' Bounds commands of one wait segment. Nested segments keep the earlier deadline.
' Returns the previous deadline for RestoreCommandDeadline.
Private Function EnterCommandDeadline(ByVal deadlineMs As Double) As Double
    EnterCommandDeadline = m_commandDeadlineMs
    If m_commandDeadlineMs <= 0# Or deadlineMs < m_commandDeadlineMs Then m_commandDeadlineMs = deadlineMs
End Function

Private Sub RestoreCommandDeadline(ByVal previousDeadlineMs As Double)
    m_commandDeadlineMs = previousDeadlineMs
End Sub

' Classifies a reached wait deadline. Continuity loss outranks 504: a timeout must never hide a
' lost or silently reconnected transport, even when both are observed at the deadline.
Private Sub SetWaitDeadlineError(ByVal timeoutMs As Long, _
                                 ByRef errNum As Long, _
                                 ByRef errDesc As String, _
                                 ByRef errSrc As String, _
                                 Optional ByVal detail As String = vbNullString)
    Dim reason As String
    If IsSessionContinuityLost(reason) Then
        errNum = ERR_SESSION_CONTINUITY_LOST
        errDesc = "SessionContinuityLost: " & reason & " (observed at wait deadline). " & _
                  "The BiDi session cannot continue on this connection."
        errSrc = "SessionContinuity"
        Exit Sub
    End If

    errNum = 504
    errDesc = "Wait condition timed out (" & timeoutMs & "ms)."
    If Len(detail) > 0 Then errDesc = errDesc & " | " & detail
    errSrc = "LogicalTimeout"
End Sub

' Only a 604 tagged by the wait-budget path is a logical timeout. Any other error, including an
' uncapped 604 or ERR_SESSION_CONTINUITY_LOST, keeps its own code.
Private Function IsWaitBudgetExhaustedError(ByVal errNum As Long, ByVal errDesc As String) As Boolean
    If errNum <> 604 Then Exit Function
    IsWaitBudgetExhaustedError = (InStr(1, errDesc, WAIT_BUDGET_EXHAUSTED_TAG, vbBinaryCompare) > 0)
End Function

Private Sub WaitRecoveryBackoffNoOfficePump(ByVal sleepMs As Long)
    Dim vSleep As Long
    vSleep = sleepMs
    If vSleep < 0 Then vSleep = 0

    Dim startedAt As Currency
    startedAt = socket_.NowTicks()

    Do
        DrainNonBlockingRecorderQueue
        If socket_.elapsedMs(startedAt) >= vSleep Then Exit Do
        socket_.YieldExecution 25, False
    Loop
End Sub

Private Sub WaitHeartbeat(Optional ByVal sleepMs As Long = 50)
    ProcessRecorderQueue

    socket_.PumpMessages 100
    ' Event-driven waits must not keep waiting (or judge idle) on a transport that can no
    ' longer deliver their events.
    AssertSessionContinuity "BiDi:WaitHeartbeat"

    Dim vSleep As Long: vSleep = sleepMs
    If vSleep < 50 Then vSleep = 50

    ' Keep receiving while idle so event arrival times stay close to the wire.
    socket_.IdleReceive vSleep
End Sub

' URL-stability polling uses the 250ms budget without the 32-message cap;
' ordinary command-side drains stay capped, while other waits retain the full drain.
Private Sub WaitHeartbeatBounded(Optional ByVal sleepMs As Long = 50)
    DrainNonBlockingRecorderQueue skipFairnessCountCap:=True

    socket_.PumpMessages 100
    AssertSessionContinuity "BiDi:WaitHeartbeatBounded"

    Dim vSleep As Long: vSleep = sleepMs
    If vSleep < 50 Then vSleep = 50

    ' While the FIFO still holds events, spend the idle slot draining them (bounded by the
    ' remaining slot time) instead of only receiving more. The slot length, and so the
    ' URL-check cadence, is unchanged. Stop when a drain makes no progress (re-entrancy guard,
    ' or the queue is not shrinking) so this never spins.
    Dim slotStartMs As Double: slotStartMs = socket_.nowMs()
    Dim remainMs As Double
    Dim depthBefore As Long, depthAfter As Long
    Do
        depthBefore = SafeEventQueueDepth()
        If depthBefore <= 0 Then Exit Do
        remainMs = CDbl(vSleep) - (socket_.nowMs() - slotStartMs)
        If remainMs < 1# Then Exit Do
        DrainNonBlockingRecorderQueue True, CLng(remainMs)
        depthAfter = SafeEventQueueDepth()
        If depthAfter >= depthBefore Then Exit Do
    Loop

    ' Keep receiving while idle so event arrival times stay close to the wire.
    remainMs = CDbl(vSleep) - (socket_.nowMs() - slotStartMs)
    If remainMs >= 1# Then socket_.IdleReceive CLng(remainMs)
End Sub

Private Function GetProbeJs(ByVal probeType As String) As String
    Dim js As String: js = ""
    Dim selArray As String: selArray = MergeToJsArray(DEFAULT_IGNORE_SELECTORS, m_userIgnoreSelectors)
    Dim netArray As String: netArray = MergeToJsArray(DEFAULT_IGNORE_NETWORK, m_userIgnoreNetworkPatterns)

    Select Case LCase$(probeType)
        Case "inject"
            ' A probe is reusable only when its version and all tracked hooks remain healthy.
            ' On repair, known wrappers are unwrapped to their saved originals; legacy wrappers
            ' are adopted once so an in-page upgrade does not stack duplicate Fetch/XHR hooks.
            js = js & "(function(){var V=" & SPA_PROBE_VERSION & ",selectors=" & selArray & ",ignoreNetwork=" & netArray & ",p=window.__vbaIdleProbe;"
            js = js & "var proto=(typeof XMLHttpRequest==='function')?XMLHttpRequest.prototype:null;"
            js = js & "var getInputDesc=()=>{try{return Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value')}catch(e){return null}};"
            js = js & "var probeHealth=()=>{var d=getInputDesc();return{versionOk:!!p&&p.version===V,fetchWrapped:(typeof window.fetch!=='function')||(!!p&&!!p.fetchWrapper&&window.fetch===p.fetchWrapper),xhrWrapped:(!proto)||(!!p&&!!p.xhrOpenWrapper&&!!p.xhrSendWrapper&&proto.open===p.xhrOpenWrapper&&proto.send===p.xhrSendWrapper),observerActive:!!p&&!!p.baseObserver,shadowObserverReady:!!p&&typeof p.observeShadowRoot==='function'&&Array.isArray(p.shadowObservers),inputWrapped:!!d&&(!!p&&!!p.inputSetterWrapper&&d.set===p.inputSetterWr"
            js = js & "apper)}};"
            js = js & "if(p){p.selectors=selectors;p.ignoreNetwork=ignoreNetwork;p.lastHealthError='';var h0=probeHealth();if(h0.versionOk&&h0.fetchWrapped&&h0.xhrWrapped&&h0.observerActive&&h0.shadowObserverReady&&h0.inputWrapped){window.__vbaSpaProbeInstalled=true;return true}}"
            js = js & "var legacy=!!(window.__vbaSpaProbeInstalled&&p&&(p.version===undefined||p.version===null));"
            js = js & "p=p||{inflightFetchCount:0,inflightXhrCount:0,lastMutationTs:performance.now(),changeList:[],changeTimes:{},inflightUrlCounts:new Map()};window.__vbaIdleProbe=p;window.__vbaSpaProbeInstalled=true;p.version=V;p.observeStart=performance.timeOrigin+performance.now();p.selectors=selectors;p.ignoreNetwork=ignoreNetwork;p.lastHealthError='';"
            js = js & "if(typeof p.inflightFetchCount!=='number')p.inflightFetchCount=0;if(typeof p.inflightXhrCount!=='number')p.inflightXhrCount=0;if(typeof p.lastMutationTs!=='number')p.lastMutationTs=performance.now();if(!Array.isArray(p.changeList))p.changeList=[];if(!p.changeTimes||typeof p.changeTimes!=='object'||Array.isArray(p.changeTimes))p.changeTimes={};if(typeof p.changeDropped!=='number')p.changeDropped=0;if(typeof p.dropRenderFirstTs!=='number')p.dropRenderFirstTs=0;if(typeof p.dropRenderLastTs!=='number')p.dropRenderLastTs=0;"
            js = js & "if(!(p.inflightUrlCounts instanceof Map)){p.inflightUrlCounts=new Map();if(p.inflightUrls&&p.inflightUrls.forEach)p.inflightUrls.forEach((u)=>p.inflightUrlCounts.set(u,1))}"
            js = js & "p.invalidSelectors=new Set();"
            js = js & "if(p.sigCount===undefined){p.sigCount=0;p.sigArmed=false;p.sigObs=null;p.visArmed=false;p.visSeen=false;p.visXPath='';p.visKind='';p.visPath=null}"
            js = js & "var gX=function(e){if(!e||e.nodeType!==1)return '';var s=[];while(e&&e.nodeType===1){if(e.id){s.unshift('//*[@id=\''+e.id+'\']');return s.join('/')}var i=1,b=e.previousSibling;while(b){if(b.nodeType===1&&b.tagName===e.tagName)i++;b=b.previousSibling}s.unshift(e.tagName.toLowerCase()+'['+i+']');e=e.parentNode}return '/'+s.join('/')};"
            js = js & "p.vChk=function(e){if(!e||!e.isConnected)return false;var s=window.getComputedStyle(e),r=e.getBoundingClientRect();return(s.display!=='none'&&s.visibility!=='hidden'&&parseFloat(s.opacity||'1')>0&&(r.width>0||r.height>0||e.getClientRects().length>0))};"
            ' Shadow arms: same per-root XPath matcher as the Shadow element resolver.
            js = js & "p.shadowResolve=function(a){if(!Array.isArray(a)||a.length===0)return null;var ev=function(x,c){var n=document.evaluate(x,c,null,9,null).singleNodeValue;return n&&n.nodeType===1?n:null};var m=function(r,x){if(r.nodeType===9)return ev(x,r);if(r.nodeType===11){var f=r.firstChild;return f?ev('..'+x,f):null}return ev('.'+x,r)};var fd=function(r,x){var n=m(r,x);if(n)return n;var z=r.querySelectorAll('*');for(var j=0;j<z.length;j++){var c=z[j];if(c.shadowRoot){n=fd(c.shadowRoot,x);if(n)return n}}return null};var e=document;for(var i=0;i<a.length;i++){e=fd(e.shadowRoot||e,String(a[i]));if(!e)return null}return e};"
            js = js & "p.armDomSignal=function(x,a){var n;try{n=document.evaluate(x,document,null,9,null).singleNodeValue}catch(e){return -2}if(!n)return -1;if(p.sigObs){try{p.sigObs.disconnect()}catch(e){}}p.sigRescan=null;p.sigCount=0;p.sigArmed=true;p.sigObs=new MutationObserver(function(ms){p.sigCount+=ms.length});p.sigObs.observe(n,{childList:true,characterData:true,subtree:true,attributes:!!a});return 0};"
            ' Shadow content arm observes the target and every ShadowRoot inside it, and rescans
            ' the target subtree on each batch so roots of newly inserted hosts are added.
            js = js & "p.obsDeep=function(n,o){var seen=new WeakSet();var sc=function(r){if(!r)return;if(!seen.has(r)){seen.add(r);try{p.sigObs.observe(r,o)}catch(e){}}if(r.shadowRoot)sc(r.shadowRoot);var z=r.querySelectorAll?r.querySelectorAll('*'):[];for(var j=0;j<z.length;j++){if(z[j].shadowRoot)sc(z[j].shadowRoot)}};p.sigRescan=function(){sc(n)};sc(n)};"
            js = js & "p.armShadowDomSignal=function(a,b){var n;try{n=p.shadowResolve(a)}catch(e){return -2}if(!n)return -1;if(p.sigObs){try{p.sigObs.disconnect()}catch(e){}}p.sigRescan=null;p.sigCount=0;p.sigArmed=true;p.sigObs=new MutationObserver(function(ms){p.sigCount+=ms.length;if(p.sigRescan)p.sigRescan()});p.obsDeep(n,{childList:true,characterData:true,subtree:true,attributes:!!b});return 0};"
            js = js & "p.armVisSignal=function(x){var n=null;try{n=document.evaluate(x,document,null,9,null).singleNodeValue}catch(e){return -2}if(n&&p.vChk(n))return -3;p.visKind='xpath';p.visXPath=x;p.visPath=null;p.visArmed=true;p.visSeen=false;return 0};"
            js = js & "p.armShadowVisSignal=function(a){var n=null;try{n=p.shadowResolve(a)}catch(e){return -2}if(n&&p.vChk(n))return -3;p.visKind='shadow';p.visXPath='';p.visPath=a.slice();p.visArmed=true;p.visSeen=false;return 0};"
            js = js & "p.disarmSignal=function(){if(p.sigObs){try{p.sigObs.disconnect()}catch(e){}p.sigObs=null}p.sigRescan=null;p.sigArmed=false;p.sigCount=0;p.visArmed=false;p.visSeen=false;p.visXPath='';p.visKind='';p.visPath=null};"
            js = js & "var uT=()=>{p.lastMutationTs=performance.now()},cR=(e)=>{if(e.slice(0,4)!=='DOM:')return false;var q=e.slice(4).trim(),l=q.toLowerCase();if(!q||l.indexOf('/head[')!==-1||l.indexOf('/title[')!==-1)return false;if(q.indexOf('[@id=')!==-1)return true;return q.split('/').filter(Boolean).length>=3},lg=(e)=>{if(e){var ts=performance.now(),ix=p.changeList.indexOf(e);p.lastMutationTs=ts;if(ix!==-1){p.changeTimes[e]=ts}else if(p.changeList.length<50){p.changeList.push(e);p.changeTimes[e]=ts}else{p.changeDropped=(p.changeDropped||0)+1;if(cR(e)){if(!p.dropRenderFirstTs)p.dropRenderFirstTs=ts;p.dropRenderLastTs=ts}}}};p.touch=uT;p.logChange=lg;"
            js = js & "var iN=(n,s)=>{if(!n)return 1;var t=(n.nodeType===1)?n:n.parentElement;if(!t)return 0;for(var i=0;i<s.length;i++){var x=s[i],k=String(x);if(p.invalidSelectors.has(k))continue;var q=t;while(q){try{if(q.closest&&q.closest(x)!==null)return 1}catch(e){p.invalidSelectors.add(k);break}var r=null;try{r=q.getRootNode?q.getRootNode():null}catch(e){}q=(r&&r.host)?r.host:null}}return 0};"
            js = js & "try{var d=getInputDesc();if(legacy&&!p.inputSetterWrapper&&d&&typeof d.set==='function'){p.inputSetterWrapper=d.set;p.inputGetterWrapper=d.get||null}else if(!(p.inputSetterWrapper&&d&&d.set===p.inputSetterWrapper&&!p.inputOriginalSet)){var bS=(p.inputSetterWrapper&&d&&d.set===p.inputSetterWrapper&&p.inputOriginalSet)?p.inputOriginalSet:(d&&d.set),bG=(p.inputGetterWrapper&&d&&d.get===p.inputGetterWrapper&&p.inputOrigi"
            js = js & "nalGet)?p.inputOriginalGet:(d&&d.get);if(bS&&bG){var sW=function(v){if(!iN(this,p.selectors||[]))lg('PROP:'+gX(this)+'[value]');return bS.call(this,v)},gW=function(){return bG.call(this)};Object.defineProperty(HTMLInputElement.prototype,'value',{set:sW,get:gW,configurable:true});p.inputOriginalSet=bS;p.inputOriginalGet=bG;p.inputSetterWrapper=sW;p.inputGetterWrapper=gW}}}catch(e){p.lastHealthError='input:'+String(e&&e.message||e)}"
            js = js & "try{if(p.baseObserver&&p.baseObserver.disconnect)p.baseObserver.disconnect()}catch(e){}p.baseObserver=null;"
            js = js & "try{if(Array.isArray(p.shadowObservers)){for(const o of p.shadowObservers){try{o.disconnect()}catch(e){}}}}catch(e){}p.shadowObservers=[];p.shadowSeen=new WeakSet();"
            js = js & "p.handleMutations=(ms)=>{ms.forEach((m)=>{if(!iN(m.target,p.selectors||[])){var t=(m.type==='characterData')?m.target.parentElement:m.target,path=gX(t),entry=(m.type==='attributes')?'ATTR:'+path+'['+m.attributeName+']':'DOM:'+path;lg(entry)}if(m.type==='childList'&&m.addedNodes){for(const n of m.addedNodes){if(n&&n.nodeType===1){try{if(n.shadowRoot)p.observeShadowRoot(n.shadowRoot)}catch(e){}try{p.scanShadowRoots(n)}catch(e){}}}}})};"
            js = js & "p.scanShadowRoots=function(r){if(!r||!r.querySelectorAll)return;var a=[];try{a=r.querySelectorAll('*')}catch(e){return}for(const c of a){try{if(c.shadowRoot)p.observeShadowRoot(c.shadowRoot)}catch(e){}}};"
            js = js & "p.observeShadowRoot=function(r){if(!r||p.shadowSeen.has(r))return false;p.shadowSeen.add(r);try{var o=new MutationObserver(p.handleMutations);o.observe(r,{childList:true,characterData:true,subtree:true,attributes:true});p.shadowObservers.push(o);p.scanShadowRoots(r);return true}catch(e){p.lastHealthError='shadow-observer:'+String(e&&e.message||e);return false}};"
            js = js & "try{p.baseObserver=new MutationObserver(p.handleMutations);p.baseObserver.observe(document,{childList:true,characterData:true,subtree:true,attributes:true});p.scanShadowRoots(document)}catch(e){p.baseObserver="
            js = js & "null;p.lastHealthError='observer:'+String(e&&e.message||e)}"
            js = js & "var __vbaMatch=function(u,pat){u=String(u||'').toLowerCase();pat=String(pat||'').toLowerCase();if(!pat)return false;if(pat.indexOf('*')<0)return u.indexOf(pat)!==-1;var a=pat.split('*'),pos=0;for(var i=0;i<a.length;i++){var q=a[i];if(!q)continue;var n=u.indexOf(q,pos);if(n<0)return false;pos=n+q.length}return true};"
            js = js & "if(typeof window.fetch==='function'){if(legacy&&!p.fetchWrapper&&window.fetch.__vbaWrapped){p.fetchWrapper=window.fetch}else if(!(p.fetchWrapper&&window.fetch===p.fetchWrapper&&!p.fetchOriginal)){var oF=(p.fetchWrapper&&window.fetch===p.fetchWrapper&&p.fetchOriginal)?p.fetchOriginal:window.fetch;p.fetchGen=(p.fetchGen||0)+1;var myFetchGen=p.fetchGen;var fW=function(u,o){if(myFetchGen!==p.fetchGen)return oF.apply(this,arguments);var r=(typeof u==='string')?u:(u&&(u.url||u.href))||'';if((p.ignoreNetwork||[]).some((pat)=>__vbaMatch(r,pat)))return oF"
            js = js & ".apply(this,arguments);p.inflightFetchCount++;p.inflightUrlCounts.set(r,(p.inflightUrlCounts.get(r)||0)+1);var dec=()=>{p.inflightFetchCount=Math.max(0,p.inflightFetchCount-1);var n=(p.inflightUrlCounts.get(r)||0)-1;if(n<=0)p.inflightUrlCounts.delete(r);else p.inflightUrlCounts.set(r,n);uT()};try{return oF.apply(this,arguments).then((r2)=>{dec();return r2}).catch((e)=>{dec();throw e})}catch(e2){dec();throw e2}};fW.__"
            js = js & "vbaWrapped=true;fW.__vbaProbeVersion=V;fW.__vbaProbeGeneration=myFetchGen;p.fetchOriginal=oF;p.fetchWrapper=fW;window.fetch=fW}}else{p.fetchOriginal=null;p.fetchWrapper=null}"
            js = js & "if(proto){if(legacy&&!p.xhrOpenWrapper&&proto.__vbaWrapped){p.xhrOpenWrapper=proto.open;p.xhrSendWrapper=proto.send}else if(!(p.xhrOpenWrapper&&p.xhrSendWrapper&&proto.open===p.xhrOpenWrapper&&proto.send===p.xhrSendWrapper&&(!p.xhrOpenOriginal||!p.xhrSendOriginal))){var oO=(p.xhrOpenWrapper&&proto.open===p.xhrOpenWrapper&&p.xhrOpenOriginal)?p.xhrOpenOriginal:proto.open,oS=(p.xhrSendWrapper&&proto.send===p.xhrSendWrap"
            js = js & "per&&p.xhrSendOriginal)?p.xhrSendOriginal:proto.send;p.xhrGen=(p.xhrGen||0)+1;var myXhrGen=p.xhrGen;var xO=function(m,u){if(myXhrGen!==p.xhrGen)return oO.apply(this,arguments);var oldUrl=this.__vbaUrl,oldDn=this.__vbaDn;this.__vbaUrl=u;this.__vbaOpening=true;var ret;try{ret=oO.apply(this,arguments)}catch(e){this.__vbaUrl=oldUrl;throw e}finally{this.__vbaOpening=false}if(oldDn&&this.__vbaDn===oldDn)oldDn();this.__vbaHooked=true;return ret},xS=function(){if(myXhrGen!==p.xhrGen)return oS.apply(this,arguments);var s=this,u=this.__vbaUrl||'';if(s.__vbaOpening&&s.__vbaDn)s.__vbaDn();if(s.__vbaDn)return oS.apply(this,arguments);if((p.ignoreNetwork||[]).some((pat)=>__vbaMatch(u,pat))){s.__vbaHooked=false;return oS.apply(this,arguments)}p.inflightXhrCount++;p.inflightUrlCounts.set(u,(p.inflightUrlCounts.get(u)||0)+1);var rs=function(){var r=s.readyState;if(r===4||r===0)dn()},dn=()=>{if(s.__vbaHooked){p.inflightXhrCoun"
            js = js & "t=Math.max(0,p.inflightXhrCount-1);var n=(p.inflightUrlCounts.get(u)||0)-1;if(n<=0)p.inflightUrlCounts.delete(u);else p.inflightUrlCounts.set(u,n);s.__vbaHooked=false;uT()}s.removeEventListener('loadend',dn);s.removeEventListener('readystatechange',rs);if(s.__vbaDn===dn)s.__vbaDn=null};s.__vbaDn=dn;this.addEventListener('loadend',dn);this.addEventListener('readystatechange',rs);try{return oS.apply(this,arguments)}catch(e2){dn();throw e2}};xO.__vbaProbeGeneration=myXhrGen;xS.__vbaProbeGeneration=myXhrGen;p.xhrOpenOriginal=oO;p.xhrSendOriginal=oS;p.xhrOpenWrapper=xO;p.xhrSendWrapper=xS;proto.open=xO;proto.send=xS;pro"
            js = js & "to.__vbaWrapped=true;proto.__vbaProbeVersion=V}}"
            js = js & "var h=probeHealth();return h.versionOk&&h.fetchWrapped&&h.xhrWrapped&&h.observerActive&&h.shadowObserverReady&&h.inputWrapped})();"

        Case "query"
            ' Query reports hook-by-hook health. VBA treats any missing/mismatched field as
            ' inactive, resets the stable window, and routes through bounded probe recovery.
            js = js & "var V=" & SPA_PROBE_VERSION & ";"
            js = js & "var p=window.__vbaIdleProbe;if(!p)return JSON.stringify({active:false,version:0,health:{versionOk:false,fetchWrapped:false,xhrWrapped:false,observerActive:false,shadowObserverReady:false,inputWrapped:false},lastHealthError:''});"
            js = js & "var proto=(typeof XMLHttpRequest==='function')?XMLHttpRequest.prototype:null,d=null;try{d=Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value')}catch(e){}"
            js = js & "var h={versionOk:p.version===V,fetchWrapped:(typeof window.fetch!=='function')||(!!p.fetchWrapper&&window.fetch===p.fetchWrapper),xhrWrapped:(!proto)||(!!p.xhrOpenWrapper&&!!p.xhrSendWrapper&&proto.open===p.xhrOpenWrapper&&proto.send===p.xhrSendWrapper),observerActive:!!p.baseObserver,shadowObserverReady:typeof p.observeShadowRoot==='function'&&Array.isArray(p.shadowObservers),inputWrapped:!!d&&(!!p.inputSetterWrapper&&d.set===p.inputSetterWrapper)};"
            js = js & "var healthy=h.versionOk&&h.fetchWrapped&&h.xhrWrapped&&h.observerActive&&h.shadowObserverReady&&h.inputWrapped;"
            js = js & "if(p.visArmed&&!p.visSeen){try{var vn=null;if(p.visKind==='shadow'&&p.visPath)vn=p.shadowResolve(p.visPath);else if(p.visXPath)vn=document.evaluate(p.visXPath,document,null,9,null).singleNodeValue;if(vn&&p.vChk&&p.vChk(vn))p.visSeen=true}catch(e){}}"
            js = js & "var res={active:healthy,version:p.version||0,timeOrigin:performance.timeOrigin,observeStart:p.observeStart||0,health:h,lastHealthError:String(p.lastHealthError||''),now:performance.now(),lastMutationTs:p.lastMutationTs,inflightFetchCount:p.inflightFetchCount,inflightXhrCount:p.inflightXhrCount,changes:p.changeList,changeTimes:p.changeTimes,inflightUrls:Array.from((p.inflightUrlCounts||new Map()).keys()),invalidSelectors:Array.from(p.invalidSelectors||[]),sigArmed:!!p.sigArmed,sigCount:p.sigCount||0,visArmed:!!p.visArmed,visSeen:!!p.visSeen,changeDropped:p.changeDropped||0,dropRenderFirstTs:p.dropRenderFirstTs||0,dropRenderLastTs:p.dropRenderLastTs||0};p.changeList=[];p.changeTimes={};p.changeDropped=0;p.dropRenderFirstTs=0;p.dropRenderLastTs=0;return JSON.stringify(res);"
    End Select
    GetProbeJs = js
End Function

' Best-effort target for infrastructure scripts such as the SPA probe. Prefers a resolved
' realm and falls back to the browsing context when realm discovery is unavailable.
' Strict realm callers must use CallScript(forceRealmTarget:=True) instead.
Private Function BuildContextTarget(ByVal contextId As String, _
                                   Optional ByVal realmId As String = "") As Dictionary
    Dim target As New Dictionary
    
    If realmId <> "" Then
        target.Add "realm", realmId
    Else
        target.Add "context", contextId
    End If
    
    Set BuildContextTarget = target
End Function

' Realm routing. Edge: a tab opened by the page can stop answering every context-targeted
' command (script.callFunction/evaluate, browsingContext.locateNodes, input.performActions)
' while script calls addressed to its window realm still answer (J-PlatPat detail tab).
' Such a context is realm-routed: CallScript/PostScript and the element resolvers address its
' window realm, locateNodes is emulated there (ExecuteRealmLocateNodes), and input.* commands,
' which accept only a context, raise a clear error instead of waiting for a reply that never
' comes. The verdict is cached per context and cleared on navigationStarted and context loss.
' Only read-only probes decide it, before the caller's command is sent, so no action is resent.
Private Function IsRealmRoutedContext(ByVal contextId As String) As Boolean
    If Len(contextId) = 0 Then Exit Function
    If m_contextRoutes Is Nothing Then Set m_contextRoutes = New Dictionary
    If m_contextRoutes.Exists(contextId) Then
        IsRealmRoutedContext = (m_contextRoutes(contextId) = "realm")
        Exit Function
    End If
    ' No probe from inside event dispatch or from inside an evaluation already in progress.
    If m_contextRouteEvaluating Or m_isProcessingQueue Then Exit Function
    If socket_ Is Nothing Then Exit Function

    m_contextRouteEvaluating = True
    Dim route As String
    On Error Resume Next
    route = EvaluateContextRoute(contextId)
    If Err.Number <> 0 Then route = "context"
    Err.Clear
    On Error GoTo 0
    m_contextRouteEvaluating = False

    m_contextRoutes(contextId) = route
    IsRealmRoutedContext = (route = "realm")
End Function

' Returns "realm" only for a top-level context opened by another one (originalOpener set) that
' (1) gives no reply to a context-targeted script call within CONTEXT_ROUTE_PROBE_MS,
' (2) answers the same call addressed to its window realm, and (3) still gives no reply to a
' second context-targeted call. (3) keeps a merely busy page on the context route.
' The unpinned main context is never probed.
Private Function EvaluateContextRoute(ByVal contextId As String) As String
    EvaluateContextRoute = "context"
    If m_mainContextState <> MainContextPinned Then
        If StrComp(contextId, m_mainContextId, vbBinaryCompare) = 0 Then Exit Function
    End If
    If Not IsOpenedTopLevelContext(contextId) Then Exit Function

    Dim t0 As Double: t0 = socket_.nowMs()
    Dim otherError As String
    Dim target As Dictionary

    Set target = New Dictionary: target.Add "context", contextId
    If TrySendRouteProbe(target, CONTEXT_ROUTE_PROBE_MS, otherError) Then Exit Function
    If Len(otherError) > 0 Then Exit Function

    Dim realmId As String
    If Not TryResolveWindowRealmForContext(contextId, realmId) Then GoTo KeepContext
    Set target = New Dictionary: target.Add "realm", realmId
    If Not TrySendRouteProbe(target, CONTEXT_ROUTE_PROBE_MS, otherError) Then GoTo KeepContext

    Set target = New Dictionary: target.Add "context", contextId
    otherError = vbNullString
    If TrySendRouteProbe(target, CONTEXT_ROUTE_CONFIRM_MS, otherError) Then GoTo KeepContext
    If Len(otherError) > 0 Then GoTo KeepContext

    EvaluateContextRoute = "realm"
    LogSignalLine "[CONTEXT-ROUTE] ctx=" & contextId & " | route=realm | reason=context-unanswered-realm-ok" & _
                  " | detectMs=" & Format$(socket_.nowMs() - t0, "0")
    Exit Function

KeepContext:
    LogSignalLine "[CONTEXT-ROUTE] ctx=" & contextId & " | route=context | reason=slow-but-not-realm-only" & _
                  " | detectMs=" & Format$(socket_.nowMs() - t0, "0")
End Function

Private Function IsOpenedTopLevelContext(ByVal contextId As String) As Boolean
    On Error GoTo failed
    Dim params As New Dictionary
    params.Add "root", contextId
    params.Add "maxDepth", 0
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.getTree", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)
    Dim tree As Object
    Set tree = ValidateProtocolResponse(raw, "browsingContext.getTree")
    Dim roots As Collection
    Set roots = GetPathObject(tree, "result.contexts")
    If roots Is Nothing Then Exit Function
    If roots.Count = 0 Then Exit Function
    If Not IsObject(roots(1)) Then Exit Function
    Dim node As Object: Set node = roots(1)
    If Len(GetPathString(node, "parent")) > 0 Then Exit Function
    IsOpenedTopLevelContext = (Len(GetPathString(node, "originalOpener")) > 0)
    Exit Function
failed:
    Err.Clear
End Function

' True when any reply (success or a protocol error) arrives within timeoutMs. A correlation
' timeout returns False with otherError empty; any other failure returns False with otherError set.
Private Function TrySendRouteProbe(ByVal target As Dictionary, _
                                   ByVal timeoutMs As Long, _
                                   ByRef otherError As String) As Boolean
    otherError = vbNullString
    Dim params As New Dictionary
    params.Add "functionDeclaration", "() => 1"
    params.Add "arguments", New Collection
    params.Add "target", target
    params.Add "awaitPromise", False

    Dim raw As String, errNum As Long, errDesc As String
    On Error Resume Next
    Err.Clear
    raw = ExecuteBiDiCommand("script.callFunction", params, True, _
                             allowAmbiguousRetry:=False, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=timeoutMs)
    errNum = Err.Number: errDesc = Err.description
    Err.Clear
    On Error GoTo 0

    If errNum = 0 Then
        TrySendRouteProbe = True
    ElseIf InStr(1, errDesc, "CommandCorrelationTimeout:", vbBinaryCompare) = 0 Then
        otherError = "Err " & CStr(errNum) & ": " & errDesc
    End If
End Function

' Resolved on every call (one script.getRealms round trip) rather than from m_cachedRealmIds,
' so a routed context that replaced its document is not addressed through a stale realm.
Private Function RequireRoutedRealmId(ByVal contextId As String, ByVal callerName As String) As String
    Dim realmId As String
    If Not TryResolveWindowRealmForContext(contextId, realmId) Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:" & callerName, _
                  "Context " & contextId & " does not answer context-targeted commands and is reached " & _
                  "through its window realm, but no window realm could be resolved."
    End If
    RequireRoutedRealmId = realmId
End Function

Private Sub RaiseIfRealmRoutedForInput(ByVal contextId As String, _
                                       ByVal feature As String, _
                                       ByVal callerName As String)
    If Not IsRealmRoutedContext(contextId) Then Exit Sub
    Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
              feature & " is not available in context " & contextId & ": this tab does not answer " & _
              "context-targeted commands, and input.* commands cannot be addressed to its window realm. " & _
              "The default element.click() and JavaScript input paths work there " & _
              "(UseTrustedClick=False, useNativeKeys:=False)."
End Sub

' browsingContext.locateNodes for a realm-routed context: document.evaluate in the window
' realm returns the first REALM_LOCATE_MAX_NODES matches as nodes, each with the same sharedId
' element reference locateNodes returns. The reply is reshaped as
' {"type":"success","result":{"nodes":[...]}}; a script exception (invalid XPath) becomes an
' "invalid selector" error like the native command, and protocol errors pass through unchanged.
Private Function ExecuteRealmLocateNodes(ByVal xpath As String, _
                                         ByVal contextId As String, _
                                         ByVal Silent As Boolean) As String
    Dim target As New Dictionary
    target.Add "realm", RequireRoutedRealmId(contextId, "browsingContext.locateNodes")

    Dim args As New Collection
    args.Add NewLocalValue("string", xpath)
    args.Add NewLocalValue("number", REALM_LOCATE_MAX_NODES)

    Dim serialization As New Dictionary
    serialization.Add "maxDomDepth", 0

    Dim params As New Dictionary
    params.Add "functionDeclaration", _
        "function(xp,max){const r=document.evaluate(xp,document,null,7,null);const a=[];" & _
        "for(let i=0;i<r.snapshotLength&&i<max;i++)a.push(r.snapshotItem(i));return a;}"
    params.Add "arguments", args
    params.Add "target", target
    params.Add "awaitPromise", False
    params.Add "serializationOptions", serialization
    params.Add "resultOwnership", "none"

    Dim raw As String
    raw = ExecuteBiDiCommand("script.callFunction", params, Silent, allowContextRetarget:=False)

    Dim json As Object
    On Error Resume Next
    Set json = WebJsonConverter.ParseJson(raw)
    On Error GoTo 0
    If json Is Nothing Then ExecuteRealmLocateNodes = raw: Exit Function
    If json.Exists("error") Then ExecuteRealmLocateNodes = raw: Exit Function

    Dim shaped As New Dictionary
    If json.Exists("id") Then shaped.Add "id", json("id")

    If LCase$(GetPathString(json, "result.type")) = "exception" Then
        shaped.Add "type", "error"
        shaped.Add "error", "invalid selector"
        shaped.Add "message", "XPath evaluation failed in the window realm: " & _
                              GetPathString(json, "result.exceptionDetails.text")
        ExecuteRealmLocateNodes = WebJsonConverter.ConvertToJson(shaped)
        Exit Function
    End If

    Dim nodes As Collection
    Set nodes = GetPathObject(json, "result.result.value")
    If nodes Is Nothing Then Set nodes = New Collection

    Dim result As New Dictionary
    result.Add "nodes", nodes
    shaped.Add "type", "success"
    shaped.Add "result", result
    ExecuteRealmLocateNodes = WebJsonConverter.ConvertToJson(shaped)
End Function

Public Property Let IgnoreSelectors(ByVal cssSelectors As String)
    If Len(Trim$(cssSelectors)) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:IgnoreSelectors", "cssSelectors is empty."
    End If

    If m_userIgnoreSelectors Is Nothing Then Set m_userIgnoreSelectors = New Collection
    m_userIgnoreSelectors.Add cssSelectors
    BumpIdleFilterRevision
End Property

Public Property Let IgnoreNetworkPatterns(ByVal urlPattern As String)
    If Len(Trim$(urlPattern)) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:IgnoreNetworkPatterns", "urlPattern is empty."
    End If

    If m_userIgnoreNetworkPatterns Is Nothing Then Set m_userIgnoreNetworkPatterns = New Collection
    m_userIgnoreNetworkPatterns.Add urlPattern
    BumpIdleFilterRevision
End Property

Private Function EnsureDictionary(ByVal dic As Dictionary) As Dictionary
    If dic Is Nothing Then
        Set EnsureDictionary = New Dictionary
    Else
        Set EnsureDictionary = dic
    End If
End Function

' MasterWaitEngine owns URL-contains and SPA-idle polling. m_waitStackDepth tracks
' nested waits, and every exit converges on cleanup.
Private Function MasterWaitEngine(ByVal mode As waitMode, _
                                  ByVal timeoutMs As Long, _
                                  ByVal intervalMs As Long, _
                                  ByRef ctx As Dictionary) As Boolean
    
    Dim vTimeout As Long: vTimeout = SanitizeMs(timeoutMs, "timeoutMs", DEFAULT_IDLE_TIMEOUT_MS)
    Dim vInterval As Long: vInterval = SanitizeMs(intervalMs, "intervalMs", 150, 100)
    Dim errNum As Long, errDesc As String, errSrc As String
    Dim startTick As Currency: startTick = socket_.NowTicks()
    Dim success As Boolean: success = False

    ' INVARIANT: every response-correlated command of this wait, including retries and context
    ' recovery, runs inside an EnterCommandDeadline segment bounded by waitDeadlineMs.
    Dim waitDeadlineMs As Double: waitDeadlineMs = socket_.nowMs() + CDbl(vTimeout)
    Dim savedDeadlineMs As Double: savedDeadlineMs = m_commandDeadlineMs
    Dim segmentPrevMs As Double
    Dim remainingMs As Long

    m_waitStackDepth = m_waitStackDepth + 1
    
    If m_waitStackDepth = 1 Then
        m_lastTelemetryTick = 0
        
        ' A new HUD instance invalidates the fingerprint and retry backoff from
        ' the previous outer wait. The first telemetry update must reach the new DOM.
        m_lastHudKey = ""
        m_lastHudRetryTick = 0
        
        On Error Resume Next
        segmentPrevMs = EnterCommandDeadline(waitDeadlineMs)
        Call Me.CallScript(GetHudJs("init"), Nothing, ResolveTargetContext(CStr(ctx("contextId"))), _
                           False, False, 2000, Silent:=True, allowAmbiguousRetry:=True)
        RestoreCommandDeadline segmentPrevMs
        Err.Clear
        On Error GoTo 0
    End If
    On Error GoTo ErrorHandler
    Do
        remainingMs = RemainingWaitBudgetMs(startTick, vTimeout)
        If remainingMs <= 0 Then
            SetWaitDeadlineError vTimeout, errNum, errDesc, errSrc
            Exit Do
        End If

        ' Queue processing and Office pumping occur only at this safe wrapper wait boundary.
        ' No command deadline is active here: Office callbacks must not inherit this budget.
        If vInterval < remainingMs Then WaitHeartbeat vInterval Else WaitHeartbeat remainingMs

        remainingMs = RemainingWaitBudgetMs(startTick, vTimeout)
        If remainingMs <= 0 Then
            SetWaitDeadlineError vTimeout, errNum, errDesc, errSrc
            Exit Do
        End If
        
        If socket_.elapsedMs(m_lastTelemetryTick) > 100 Then
            segmentPrevMs = EnterCommandDeadline(waitDeadlineMs)
            Call UpdateWaitTelemetry(mode, ctx)
            RestoreCommandDeadline segmentPrevMs
            m_lastTelemetryTick = socket_.NowTicks()
        End If
        
        segmentPrevMs = EnterCommandDeadline(waitDeadlineMs)
        On Error Resume Next
        success = EvaluateWaitCondition(mode, ctx)
        Dim evalErrNum As Long: evalErrNum = Err.Number
        Dim evalErrDesc As String: evalErrDesc = Err.description
        Dim evalErrSrc As String: evalErrSrc = Err.source
        Err.Clear
        On Error GoTo ErrorHandler
        RestoreCommandDeadline segmentPrevMs

        ' Decision order: success, non-timeout error, budget exhaustion, unmet condition at the
        ' deadline. A sampled success is kept even if it returns at the deadline: the per-command
        ' budget bounds that overrun to about one round trip.
        If evalErrNum = 0 Then
            If success Then Exit Do
        ElseIf IsWaitBudgetExhaustedError(evalErrNum, evalErrDesc) Then
            success = False
            SetWaitDeadlineError vTimeout, errNum, errDesc, errSrc, evalErrDesc
            Exit Do
        Else
            success = False
            errNum = evalErrNum: errDesc = evalErrDesc: errSrc = evalErrSrc
            Exit Do
        End If
    Loop

CleanExit:
    ' The deadline segment never outlives this wait, including the ErrorHandler path.
    RestoreCommandDeadline savedDeadlineMs

    m_waitStackDepth = m_waitStackDepth - 1
    If m_waitStackDepth < 0 Then m_waitStackDepth = 0

    On Error Resume Next
    ' Keep the HUD while an outer nested wait is still active. Removal is best-effort and may
    ' outlive an exhausted budget by at most WAIT_CLEANUP_GRACE_MS.
    If m_waitStackDepth = 0 Then
        Dim cleanupDeadlineMs As Double: cleanupDeadlineMs = socket_.nowMs() + WAIT_CLEANUP_GRACE_MS
        If waitDeadlineMs > cleanupDeadlineMs Then cleanupDeadlineMs = waitDeadlineMs
        segmentPrevMs = EnterCommandDeadline(cleanupDeadlineMs)
        If RemainingWaitBudgetMs(startTick, vTimeout) > 0 Then
            Call Me.CallScript(GetHudJs("remove"), Nothing, ResolveTargetContext(CStr(ctx("contextId"))), _
                               False, False, 1000, Silent:=True, allowAmbiguousRetry:=True)
        Else
            Call Me.PostScript(GetHudJs("remove"), Nothing, ResolveTargetContext(CStr(ctx("contextId"))))
        End If
        RestoreCommandDeadline segmentPrevMs
    End If
    
    Err.Clear
    On Error GoTo 0
    
    If errNum <> 0 Then
        ' HALT escalation applies only to logical timeout 504 with pending requests; other errors
        ' retain their original codes for recovery or best-effort handling.
        On Error Resume Next
        Dim inflightDetail As String: inflightDetail = ""
        Dim ignoreLines As String, ignoreCode As String
        If ctx.Exists("lastInflightUrls") Then
            Dim Urls As Collection: Set Urls = ctx("lastInflightUrls")
            If Not Urls Is Nothing Then
                Dim urlCount As Long: urlCount = Urls.Count
                Dim ui As Long
                For ui = 1 To urlCount
                    If ui <= 10 Then
                        inflightDetail = inflightDetail & vbCrLf & "  " & CStr(Urls(ui))
                        ignoreCode = IdleIgnoreCodeLine(CStr(Urls(ui)))
                        If Len(ignoreCode) > 0 And InStr(1, ignoreLines, ignoreCode, vbBinaryCompare) = 0 Then
                            ignoreLines = ignoreLines & ignoreCode & vbCrLf
                        End If
                    End If
                Next ui
                If urlCount > 10 Then
                    inflightDetail = inflightDetail & vbCrLf & "  ... and " & (urlCount - 10) & " more"
                End If
            End If
        End If
        On Error GoTo 0
        
        ' Pending counts are authoritative for SPA waits. URL details are diagnostic only because
        ' concurrent requests to the same URL may collapse in the JavaScript Set.
        Dim pendingFetch As Long
        Dim pendingXhr As Long
        If mode = WaitMode_SpaIdle Then
            If ctx.Exists("lastInflFetch") Then pendingFetch = CLng(ctx("lastInflFetch"))
            If ctx.Exists("lastInflXhr") Then pendingXhr = CLng(ctx("lastInflXhr"))
        End If
        Dim hasPendingNetwork As Boolean
        hasPendingNetwork = (pendingFetch > 0 Or pendingXhr > 0)
        
        ' Record failure outcome before raising so saved logs distinguish timeout, halt, and
        ' non-504 error.
        Dim endStatus As String
        If errNum = 504 And hasPendingNetwork Then
            endStatus = "HALT"
        ElseIf errNum = 504 Then
            endStatus = "TIMEOUT"
        Else
            endStatus = "ERROR"
        End If
        On Error Resume Next
        Call WriteSpaWaitEnd(endStatus, mode, ctx, startTick)
        ' Consume one-shot arms on success and failure, after END logging, to prevent stale gates.
        If mode = WaitMode_SpaIdle Then ConsumeSignalArms CStr(ctx("contextId"))
        Err.Clear
        On Error GoTo 0

        If errNum = 504 And hasPendingNetwork Then
            ' A 504 with pending requests becomes non-absorbable ERR_CONSENSUS_HALT.
            Debug.Print String(60, "=")
            Debug.Print "[" & Format(Now, "hh:mm:ss") & "] CONSENSUS HALT"
            Debug.Print "  Pending counts: Fetch=" & pendingFetch & "; XHR=" & pendingXhr
            If Len(inflightDetail) > 0 Then
                Debug.Print "  Pending URLs:" & inflightDetail
                If Len(ignoreLines) > 0 Then
                    ' Whether a request is background traffic is the user's decision: ignoring a
                    ' data request would let the wait finish before the data arrives.
                    Debug.Print "  If a request above is only background traffic (telemetry, polling),"
                    Debug.Print "  copy its line below to right after bidi.ConnectTo and run again:"
                    Debug.Print ignoreLines & "  Do NOT copy lines for requests that load page data."
                End If
            Else
                Debug.Print "  Pending URLs: (details unavailable)"
            End If
            Debug.Print String(60, "=")
            
            Dim haltMsg As String
            haltMsg = "CONSENSUS HALT: SPA stability consensus was not reached." & vbCrLf & _
                      "Pending Fetch=" & pendingFetch & "; XHR=" & pendingXhr & "." & vbCrLf & _
                      "Check Immediate Window for details."
            
            Err.Raise ERR_CONSENSUS_HALT, "BiDi:MasterWaitEngine:" & errSrc, haltMsg
        Else
            ' DOM-only 504 and non-504 errors retain their codes; TrySyncPhase may absorb them.
            Err.Raise errNum, "BiDi:MasterWaitEngine:" & errSrc, errDesc
        End If
    End If
    
    If success Then
        On Error Resume Next
        Call WriteSpaWaitEnd("STABLE", mode, ctx, startTick)
        If mode = WaitMode_SpaIdle Then ConsumeSignalArms CStr(ctx("contextId"))
        On Error GoTo 0
    End If

    MasterWaitEngine = success
    Exit Function

ErrorHandler:
    errNum = Err.Number: errDesc = Err.description: errSrc = Err.source
    Resume CleanExit
End Function

' SPA-WAIT-END records outcome, elapsed time, achieved DOM quiet, poll-observed confirmation-window
' duration, and network counters. stableWindowMs is diagnostic duration, not a safety-margin score.
Private Sub WriteSpaWaitEnd(ByVal outcome As String, _
                            ByVal mode As waitMode, _
                            ByRef ctx As Dictionary, _
                            ByVal startTick As Currency)
    If Not m_isRecording Then Exit Sub
    If mode <> WaitMode_SpaIdle Then Exit Sub
    If ctx Is Nothing Then Exit Sub
    If m_recorderLogs Is Nothing Then Exit Sub

    Dim minStableMs As Long
    If ctx.Exists("minStableMs") Then minStableMs = CLng(ctx("minStableMs"))

    Dim domQuietMs As Double
    If ctx.Exists("lastJsIdleDuration") Then domQuietMs = CDbl(ctx("lastJsIdleDuration"))

    Dim inflFetch As Long, inflXhr As Long
    If ctx.Exists("lastInflFetch") Then inflFetch = CLng(ctx("lastInflFetch"))
    If ctx.Exists("lastInflXhr") Then inflXhr = CLng(ctx("lastInflXhr"))

    Dim stableWindowMs As Double
    If ctx.Exists("lastStableWindowMs") Then stableWindowMs = CDbl(ctx("lastStableWindowMs"))

    Dim changeOverflow As Long
    If ctx.Exists("changeOverflow") Then changeOverflow = CLng(ctx("changeOverflow"))

    Dim elapsedMs As Double: elapsedMs = socket_.elapsedMs(startTick)

    Dim probeHealthy As Boolean
    If ctx.Exists("probeHealthy") Then probeHealthy = CBool(ctx("probeHealthy"))

    Dim probeInitializations As Long
    If ctx.Exists("probeInitializations") Then probeInitializations = CLng(ctx("probeInitializations"))

    Dim probeRecoveries As Long
    If ctx.Exists("probeRecoveries") Then probeRecoveries = CLng(ctx("probeRecoveries"))

    Dim probeDetectedUnhealthyMs As Double
    probeDetectedUnhealthyMs = ProbeDetectedUnhealthyTotalMs(ctx, socket_.nowMs())

    Dim relTime As String
    relTime = Format((socket_.nowMs() / 1000) - m_recorderStartTime, "0.00") & "s"

    ' Signal END status distinguishes miss (evidence never arrived) from hit-but-unsettled.
    ' Build it before arms are consumed.
    Dim sigEndDesc As String: sigEndDesc = BuildSignalEndDesc()

    PushTimelineLine "[" & relTime & "] [SPA-WAIT-END] " & outcome & _
                     " | elapsedMs=" & Format(elapsedMs, "0") & _
                     " | domQuietMs=" & Format(domQuietMs, "0") & _
                     " | stableWindowMs=" & Format(stableWindowMs, "0") & _
                     " | minStableMs=" & minStableMs & _
                     " | fetch=" & inflFetch & _
                     " | xhr=" & inflXhr & _
                     " | probeHealthy=" & LCase$(CStr(probeHealthy)) & _
                     " | probeInitializations=" & CStr(probeInitializations) & _
                     " | probeRecoveries=" & CStr(probeRecoveries) & _
                     " | detectedUnhealthyMs=" & Format(probeDetectedUnhealthyMs, "0") & _
                     " | changeOverflow=" & CStr(changeOverflow) & _
                     IIf(Len(sigEndDesc) > 0, " | signal=" & sigEndDesc, "")

    ' Wait spans let Stop-time BODY selection prefer responses around synchronized actions.
    If ctx.Exists("bodySpanBeginSec") Then
        If m_bodyWaitSpans Is Nothing Then Set m_bodyWaitSpans = New Collection
        If m_bodyWaitSpans.Count < 1000 Then _
            m_bodyWaitSpans.Add Array(CDbl(ctx("bodySpanBeginSec")), (socket_.nowMs() / 1000) - m_recorderStartTime)
    End If

    m_carryoverNoteArmedThisWait = False
    m_carryoverNoteEmittedThisWait = False
End Sub

Private Sub BeginProbeInitializationEpisode(ByRef ctx As Dictionary, _
                                           ByVal currentMs As Double, _
                                           ByVal targetCtx As String)
    If ctx Is Nothing Then Exit Sub

    ctx("probeHealthy") = False
    If Not CBool(ctx("probeInitializingActive")) Then
        ctx("probeInitializingActive") = True
        ctx("probeInitializingSinceMs") = currentMs
        ctx("probeInitializationAttempts") = 0
        LogProbeDiagnosticLine "[SPA-PROBE-INITIALIZING] reason=new-document-or-first-use | ctx=" & targetCtx
    End If
End Sub

Private Sub NoteProbeInitializationAttempt(ByRef ctx As Dictionary)
    If ctx Is Nothing Then Exit Sub
    ctx("probeInitializationAttempts") = CLng(ctx("probeInitializationAttempts")) + 1
End Sub

Private Sub CompleteProbeInitialization(ByRef ctx As Dictionary, _
                                        ByVal currentMs As Double, _
                                        ByVal targetCtx As String)
    If ctx Is Nothing Then Exit Sub

    ctx("probeHealthy") = True
    If Not CBool(ctx("probeInitializingActive")) Then Exit Sub

    Dim initMs As Double
    initMs = currentMs - CDbl(ctx("probeInitializingSinceMs"))
    If initMs < 0 Then initMs = 0

    ctx("probeInitializations") = CLng(ctx("probeInitializations")) + 1
    ctx("stableStart") = currentMs
    ctx("stableWindowStarted") = False
    ctx("lastStableWindowMs") = 0#

    LogProbeDiagnosticLine "[SPA-PROBE-READY] initMs=" & Format(initMs, "0") & _
                           " | attempts=" & CStr(ctx("probeInitializationAttempts")) & _
                           " | ctx=" & targetCtx

    ctx("probeInitializingActive") = False
    ctx("probeInitializingSinceMs") = 0#
    ctx("probeInitializationAttempts") = 0
End Sub

Private Sub BeginProbeUnhealthyEpisode(ByRef ctx As Dictionary, ByVal currentMs As Double)
    If ctx Is Nothing Then Exit Sub

    ctx("probeHealthy") = False
    If Not CBool(ctx("probeUnhealthyActive")) Then
        ctx("probeUnhealthyActive") = True
        ctx("probeUnhealthySinceMs") = currentMs
        ctx("probeRecoveryAttempts") = 0
    End If
End Sub

Private Sub NoteProbeReinjectionAttempt(ByRef ctx As Dictionary)
    If ctx Is Nothing Then Exit Sub
    ctx("probeRecoveryAttempts") = CLng(ctx("probeRecoveryAttempts")) + 1
End Sub

Private Sub CompleteProbeRecovery(ByRef ctx As Dictionary, _
                                  ByVal currentMs As Double, _
                                  ByVal targetCtx As String)
    If ctx Is Nothing Then Exit Sub

    ctx("probeHealthy") = True
    If Not CBool(ctx("probeUnhealthyActive")) Then Exit Sub

    Dim episodeMs As Double
    episodeMs = currentMs - CDbl(ctx("probeUnhealthySinceMs"))
    If episodeMs < 0 Then episodeMs = 0

    ctx("probeDetectedUnhealthyMs") = CDbl(ctx("probeDetectedUnhealthyMs")) + episodeMs
    ctx("probeRecoveries") = CLng(ctx("probeRecoveries")) + 1
    ctx("stableStart") = currentMs
    ctx("stableWindowStarted") = False
    ctx("lastStableWindowMs") = 0#

    LogProbeDiagnosticLine "[SPA-PROBE-RECOVERED] detectedUnhealthyMs=" & Format(episodeMs, "0") & _
                           " | attempts=" & CStr(ctx("probeRecoveryAttempts")) & _
                           " | ctx=" & targetCtx

    ctx("probeUnhealthyActive") = False
    ctx("probeUnhealthySinceMs") = 0#
    ctx("probeRecoveryAttempts") = 0
End Sub

Private Function ProbeDetectedUnhealthyTotalMs(ByRef ctx As Dictionary, ByVal currentMs As Double) As Double
    If ctx Is Nothing Then Exit Function

    Dim totalMs As Double
    totalMs = CDbl(ctx("probeDetectedUnhealthyMs"))

    If CBool(ctx("probeUnhealthyActive")) Then
        Dim activeMs As Double
        activeMs = currentMs - CDbl(ctx("probeUnhealthySinceMs"))
        If activeMs > 0 Then totalMs = totalMs + activeMs
    End If

    ProbeDetectedUnhealthyTotalMs = totalMs
End Function

Private Function EvaluateWaitCondition(ByVal mode As waitMode, ByRef ctx As Dictionary) As Boolean
    Const MAX_RECOVERY_ATTEMPTS As Long = 8

    If ctx Is Nothing Then Exit Function

    Dim targetCtx As String: targetCtx = ResolveTargetContext(CStr(ctx("contextId")))

    Select Case mode
        Case WaitMode_UrlContains
            EvaluateWaitCondition = (InStr(GetCurrentUrl(targetCtx, True), CStr(ctx("partialUrl"))) > 0)

        Case WaitMode_SpaIdle
            Dim probeQueryStartMs As Double: probeQueryStartMs = socket_.nowMs()
            Dim probe As Dictionary: Set probe = QuerySpaProbe(targetCtx)
            Dim probeQueryEndMs As Double: probeQueryEndMs = socket_.nowMs()
            Dim probeSampleVbaMs As Double: probeSampleVbaMs = (probeQueryStartMs + probeQueryEndMs) / 2#
            Dim probeSampleUncertaintyMs As Double: probeSampleUncertaintyMs = (probeQueryEndMs - probeQueryStartMs) / 2#
            If probeSampleUncertaintyMs < 0 Then probeSampleUncertaintyMs = 0

            ' QuerySpaProbe drains changeList even when health is false. Preserve current-version
            ' activity/render diagnostics before readiness decides whether this sample may affect
            ' consensus. The query midpoint maps the VBA monotonic clock to page epoch time for the
            ' network completion interval model.
            ProcessSpaProbeChangesForDiagnostics probe, ctx, probeSampleVbaMs, probeSampleUncertaintyMs

            Dim isProbeActive As Boolean: isProbeActive = IsSpaProbeReady(probe)

            If isProbeActive Then
                Dim healthyNowMs As Double: healthyNowMs = socket_.nowMs()

                If CBool(ctx("probeInitializingActive")) Then
                    CompleteProbeInitialization ctx, healthyNowMs, targetCtx
                Else
                    CompleteProbeRecovery ctx, healthyNowMs, targetCtx
                End If
                MarkProbeKnownReadyForDocument targetCtx
                ctx("probeHealthy") = True
                ctx("missingProbeCount") = 0
                If m_navigationDetected And m_navigationContextId = targetCtx Then
                    m_navigationDetected = False
                    m_navigationContextId = ""
                End If
                ResetSpaProbeHealthBurst ctx

                EvaluateWaitCondition = EvaluateSpaIdleCondition(probe, ctx, healthyNowMs)

                Set probe = Nothing
            Else
                Dim unhealthyNowMs As Double: unhealthyNowMs = socket_.nowMs()
                Dim isInitialProbeForDocument As Boolean
                isInitialProbeForDocument = CBool(ctx("probeInitializingActive")) Or _
                                            Not IsProbeKnownReadyForDocument(targetCtx)

                If isInitialProbeForDocument Then
                    BeginProbeInitializationEpisode ctx, unhealthyNowMs, targetCtx
                Else
                    BeginProbeUnhealthyEpisode ctx, unhealthyNowMs
                End If

                ' No unverified sample contributes stability evidence.
                If ctx.Exists("lastInflightUrls") Then ctx.Remove "lastInflightUrls"

                ' navigationStarted is one-shot. A new document is initialization, not an
                ' unhealthy/recovery incident.
                If m_navigationDetected And m_navigationContextId = targetCtx Then
                    m_navigationDetected = False
                    m_navigationContextId = ""

                    On Error Resume Next
                    Call UpdateMainContextId(True, True)
                    On Error GoTo 0

                    ctx("stableStart") = socket_.nowMs()
                    ctx("stableWindowStarted") = False
                    ctx("missingProbeCount") = 0

                    If m_debugMode Then
                        Debug.Print "BiDi: Predictive probe injection (navigationStarted shortcut)"
                    End If
                    If isInitialProbeForDocument Then
                        NoteProbeInitializationAttempt ctx
                    Else
                        NoteProbeReinjectionAttempt ctx
                    End If
                    Call StartSpaIdleProbe(targetCtx)

                    EvaluateWaitCondition = False
                    Exit Function
                End If

                If Not isInitialProbeForDocument Then TrackSpaProbeUnhealthy probe, ctx, targetCtx

                Dim bCount As Long: bCount = CLng(ctx("missingProbeCount")) + 1
                ctx("missingProbeCount") = bCount
                ctx("stableStart") = unhealthyNowMs
                ctx("stableWindowStarted") = False
                ctx("lastStableWindowMs") = 0#

                If bCount > MAX_RECOVERY_ATTEMPTS Then
                    Dim lastProbeHealth As String
                    If Not isInitialProbeForDocument Then
                        TrackSpaProbeUnhealthy probe, ctx, targetCtx, True
                        If ctx.Exists("lastProbeHealthSummary") Then
                            lastProbeHealth = CStr(ctx("lastProbeHealthSummary"))
                        End If
                    End If
                    If Len(lastProbeHealth) = 0 Then lastProbeHealth = BuildSpaProbeHealthSummary(probe)

                    Err.Raise 505, "BiDi:ConsensusError", _
                        "SPA Consensus Panic: Stability probe failed to " & _
                        IIf(isInitialProbeForDocument, "initialize", "recover") & " after " & _
                        MAX_RECOVERY_ATTEMPTS & " attempts. The page state is too volatile. " & _
                        "Last probe health: " & lastProbeHealth
                End If

                If m_debugMode Then
                    Debug.Print "BiDi: SPA Probe inactive. Attempting injection (#" & bCount & ")..."
                End If
                If isInitialProbeForDocument Then
                    NoteProbeInitializationAttempt ctx
                Else
                    NoteProbeReinjectionAttempt ctx
                End If
                Call StartSpaIdleProbe(targetCtx)

                EvaluateWaitCondition = False
            End If
    End Select
End Function

' ExecuteBaseAction is the three-stage interaction funnel; retry classification, not
' procedure success alone, decides whether another attempt is safe.
Private Function ExecuteBaseAction(ByVal contextId As String, _
                                    ByVal jsKey As String, _
                                    ByVal args As Collection, _
                                    Optional ByVal waitNetwork As Boolean = True, _
                                    Optional ByVal minStable As Long = DEFAULT_IDLE_STABLE_MS, _
                                    Optional ByVal awaitPromise As Boolean = True, _
                                    Optional ByVal maxRetries As Long = DEFAULT_STALE_RETRIES, _
                                    Optional ByVal maxTimeout As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                    Optional ByVal checkUrl As Boolean = False, _
                                    Optional ByVal retryLocatorKind As ElementLocatorKind = ElementLocatorNone, _
                                    Optional ByVal retryLocator As Variant, _
                                    Optional ByVal retrySearchTimeoutMs As Long = 10000, _
                                    Optional ByVal retryCallerName As String = "") As String
    ResetLastSyncState
    Dim retryCount As Long
    Dim localErrNum As Long
    Dim localErrDesc As String
    Dim localErrSrc As String
    Dim callResult As String
    Dim status As Long

    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    Dim vStable As Long: vStable = SanitizeMs(minStable, "minStableMs", DEFAULT_IDLE_STABLE_MS)
    Dim vTimeout As Long: vTimeout = SanitizeMs(maxTimeout, "maxTimeoutMs", DEFAULT_IDLE_TIMEOUT_MS)
    Dim currentArgs As Collection
    Set currentArgs = args

    Do While retryCount <= maxRetries
        status = TryPreparePhase(targetCtx, waitNetwork, (retryCount > 0), _
                                 localErrNum, localErrDesc, localErrSrc)
        If status = 0 Then
            status = TryExecutePhase(targetCtx, jsKey, currentArgs, awaitPromise, vTimeout, _
                                     callResult, localErrNum, localErrDesc, localErrSrc)
        End If

        If status = 0 Then
            Call TrySyncPhase(targetCtx, waitNetwork, vStable, vTimeout, checkUrl)
            ExecuteBaseAction = callResult
            Exit Function
        End If
        Dim staleFailure As Boolean
        staleFailure = IsStaleElementFailure(status, localErrSrc, localErrDesc)

        If status = ERR_ACTION_FAILED And Not staleFailure Then Exit Do

        ' Never replay an ambiguous action that could duplicate state or overlap.
        If IsUnsafeToRetryAfterAmbiguousOutcome(jsKey) And _
           IsAmbiguousDispatchFailure(status, localErrSrc, localErrDesc) Then Exit Do

        retryCount = retryCount + 1
        If retryCount <= maxRetries Then
            If m_debugMode Then
                Debug.Print "BiDi: Action '" & jsKey & "' failed (Status:" & status & "). " & _
                            "Attempting retry " & retryCount & "/" & maxRetries & "..."
            End If

            WaitHeartbeat 500

            If staleFailure And retryLocatorKind <> ElementLocatorNone Then
                Dim freshSharedId As String
                Dim resolverName As String

                If IsMissing(retryLocator) Then
                    Err.Raise ERR_ACTION_FAILED, "BiDi:ExecuteBaseAction", _
                              "Retry locator is missing for stale-element recovery."
                End If

                resolverName = retryCallerName
                If Len(resolverName) = 0 Then resolverName = "ExecuteBaseAction"

                ' Same preference as the initial resolve, so a retry cannot switch targets.
                freshSharedId = ResolveElementSharedId( _
                    retryLocatorKind, retryLocator, targetCtx, retrySearchTimeoutMs, resolverName, _
                    preferVisible:=PrefersVisibleTarget(jsKey))

                Set currentArgs = ReplaceFirstElementReference(currentArgs, freshSharedId)

                If m_debugMode Then
                    Debug.Print "BiDi: Stale element re-resolved via " & _
                                ElementLocatorKindName(retryLocatorKind) & "."
                End If
            End If
        End If
    Loop

    If localErrNum = 0 Then localErrNum = ERR_ACTION_FAILED
    If Len(localErrDesc) = 0 Then localErrDesc = "Unexpected execution state in ExecuteBaseAction."
    Err.Raise localErrNum, localErrSrc, localErrDesc
End Function

' INVARIANT: call only at a top-level action or session boundary. Never call from
' a path reachable during TrySyncPhase/SyncAfterAction; an inner reset would erase
' the outer action's synchronization result.
Private Sub ResetLastSyncState()
    m_lastSyncAttempted = False
    m_lastSyncSucceeded = False
    m_lastSyncErrorNumber = 0
    m_lastSyncErrorSource = vbNullString
    m_lastSyncErrorDescription = vbNullString
End Sub

Private Sub RecordSyncFailure(ByVal errorNumber As Long, _
                              ByVal errorSource As String, _
                              ByVal errorDescription As String)
    m_lastSyncSucceeded = False
    m_lastSyncErrorNumber = errorNumber
    m_lastSyncErrorSource = errorSource
    m_lastSyncErrorDescription = errorDescription
End Sub

Private Sub RunRequiredSpaSync(ByVal contextId As String, _
                               ByVal minStableMs As Long, _
                               ByVal maxTimeoutMs As Long)
    m_lastSyncAttempted = True
    On Error GoTo failed
    WaitForNetworkIdleSpa minStableMs, maxTimeoutMs, contextId
    m_lastSyncSucceeded = True
    Exit Sub

failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.source
    Dim errorDescription As String: errorDescription = Err.description
    RecordSyncFailure errorNumber, errorSource, errorDescription
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

Private Sub SyncAfterAction(ByVal contextId As String, _
                            ByVal minStableMs As Long, _
                            ByVal maxTimeoutMs As Long, _
                            Optional ByVal checkUrl As Boolean = False)
    
    WaitHeartbeat 50

    Dim urlStable As Boolean: urlStable = True
    Dim urlErrNum As Long
    Dim urlErrSrc As String
    Dim urlErrDesc As String
    
    If checkUrl Then
        If m_debugMode Then Debug.Print ">>> [Sync] Page navigation mode active."

        urlStable = False
        On Error Resume Next
        Err.Clear
        urlStable = WaitForUrlStability(contextId, 200, 3000)
        urlErrNum = Err.Number
        urlErrSrc = Err.source
        urlErrDesc = Err.description
        Err.Clear
        If StrComp(contextId, m_mainContextId, vbBinaryCompare) = 0 Then
            UpdateMainContextId True
        End If
        If urlErrNum = 0 And Err.Number <> 0 Then
            urlErrNum = Err.Number
            urlErrSrc = Err.source
            urlErrDesc = Err.description
        End If
        On Error GoTo 0
    End If
    ProcessRecorderQueue
    
    WaitForNetworkIdleSpa minStableMs, maxTimeoutMs, contextId

    ' URL stabilization is diagnostic/best-effort for the completed action, but it must not
    ' be reported as a successful sync when the bounded URL window actually expired.
    If urlErrNum <> 0 Then Err.Raise urlErrNum, urlErrSrc, urlErrDesc
    If checkUrl And Not urlStable Then
        Err.Raise 504, "LogicalTimeout", _
            "URL and readyState did not remain stable within 3000ms."
    End If
End Sub

' Polling commands distinguish transient document/context churn from fatal protocol errors.
' Only the former may continue; malformed responses and contract errors remain visible.
Private Function TryGetPollingResponse( _
    ByVal jsonRaw As String, _
    ByVal methodName As String, _
    ByRef parsedJson As Object, _
    ByRef pendingErrorSummary As String, _
    ByRef lastLoggedErrorSummary As String) As Boolean

    Set parsedJson = Nothing

    Dim json As Object
    On Error Resume Next
    Set json = WebJsonConverter.ParseJson(jsonRaw)
    On Error GoTo 0

    If json Is Nothing Then
        Err.Raise vbObjectError + 512, "BiDi:" & methodName, _
                  "Response is not valid JSON."
    End If

    If json.Exists("error") Then
        Dim errType As String: errType = GetPathString(json, "error")
        Dim errMsg As String: errMsg = GetPathString(json, "message")
        Dim summary As String: summary = "[" & errType & "] " & errMsg

        If IsRetryablePollingProtocolError(methodName, errType, errMsg) Then
            pendingErrorSummary = summary
            If m_debugMode And summary <> lastLoggedErrorSummary Then
                Debug.Print "BiDi: Transient protocol error in " & methodName & _
                            "; polling continues. " & summary
            End If
            lastLoggedErrorSummary = summary
            Exit Function
        End If
    End If

    Set parsedJson = ValidateProtocolResponse(jsonRaw, methodName)
    pendingErrorSummary = vbNullString
    TryGetPollingResponse = True
End Function

Private Function IsRetryablePollingProtocolError( _
    ByVal methodName As String, _
    ByVal errType As String, _
    ByVal errMsg As String) As Boolean

    Dim normalizedMethod As String: normalizedMethod = LCase$(methodName)
    Dim normalizedType As String: normalizedType = LCase$(Trim$(errType))

    If normalizedMethod = "browsingcontext.locatenodes" Then
        If normalizedType = "no such frame" Or _
           normalizedType = "no such node" Or _
           normalizedType = "stale element reference" Then
            IsRetryablePollingProtocolError = True
            Exit Function
        End If
    ElseIf normalizedMethod = "browsingcontext.gettree" Then
        If normalizedType = "no such frame" Or normalizedType = "no such node" Then
            IsRetryablePollingProtocolError = True
            Exit Function
        End If
    Else
        Exit Function
    End If

    If normalizedType <> "unknown error" Then Exit Function

    Dim msg As String: msg = LCase$(errMsg)
    IsRetryablePollingProtocolError = _
        (InStr(msg, "inspected target navigated or closed") > 0) Or _
        (InStr(msg, "execution context was destroyed") > 0) Or _
        (InStr(msg, "document was unloaded") > 0) Or _
        (InStr(msg, "target navigated") > 0) Or _
        (InStr(msg, "node is detached from document") > 0) Or _
        (InStr(msg, "cannot find context") > 0) Or _
        ((InStr(msg, "context") > 0) And _
         ((InStr(msg, "destroyed") > 0) Or _
          (InStr(msg, "gone") > 0) Or _
          (InStr(msg, "closed") > 0) Or _
          (InStr(msg, "not found") > 0)))
End Function

Private Sub RaiseIfPollingEndedOnProtocolError( _
    ByVal methodName As String, _
    ByVal pendingErrorSummary As String)

    If Len(pendingErrorSummary) = 0 Then Exit Sub

    Err.Raise ERR_BIDI_PROTOCOL, "BiDi:Protocol:" & methodName, _
              "Polling ended while the remote end was returning a retryable protocol error. " & _
              "Last error: " & pendingErrorSummary
End Sub

Private Function ValidateProtocolResponse(ByVal jsonRaw As String, ByVal methodName As String) As Object
    Dim json As Object

    ' Limit OERN to ParseJson; malformed JSON becomes Nothing, while later structural errors
    ' must remain visible.
    On Error Resume Next
    Set json = WebJsonConverter.ParseJson(jsonRaw)
    On Error GoTo 0

    If json Is Nothing Then
        Err.Raise vbObjectError + 512, "BiDi:" & methodName, "Response is not valid JSON."
    End If

    If json.Exists("error") Then
        Dim errType As String: errType = json("error")
        Dim errMsg As String: errMsg = GetPathString(json, "message")
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:Protocol:" & methodName, "[" & errType & "] " & errMsg
    End If

    Dim excDetails As Object
    Set excDetails = GetPathObject(json, "result.exceptionDetails")

    If Not excDetails Is Nothing Then
        Dim jsErrDetail As String
        jsErrDetail = GetPathString(json, "result.exceptionDetails.text")

        If m_debugMode Then
            Debug.Print "--- BIDI JS ERROR REPORT | Method: " & methodName & " ---"
            Debug.Print FormatJavaScriptError(excDetails)
        End If

        Err.Raise ERR_JS_EXCEPTION, "BiDi:JSException:" & methodName, jsErrDetail
    End If

    Set ValidateProtocolResponse = json
End Function

Private Function UnwrapSafetyShell(ByVal json As Object, ByVal methodName As String) As Object
    Dim resultObj As New Dictionary ' Container for normalized output

    Dim rawVal As Variant
    Assign rawVal, GetPathValue(json, "result.result.value")

    Dim isWrapped As Boolean: isWrapped = False

    If VarType(rawVal) = vbString Then
        Dim sVal As String: sVal = Trim(CStr(rawVal))
        If Left(sVal, 1) = "{" And Right(sVal, 1) = "}" Then
            Dim innerJson As Object
            On Error Resume Next
            Set innerJson = WebJsonConverter.ParseJson(sVal)
            On Error GoTo 0

            If Not innerJson Is Nothing Then
                If innerJson.Exists("status") Then
                    isWrapped = True

                    Dim shellStatus As String
                    shellStatus = CStr(innerJson("status"))

                    Select Case shellStatus
                        Case "timeout"
                            Err.Raise 517, "BiDi:SafetyTimeout:" & methodName, _
                                "Safety Shell timeout: the wrapper stopped waiting, but the browser-side task may still be running."

                        Case "error"
                            Dim shellMsg As String
                            If innerJson.Exists("message") Then
                                shellMsg = CStr(innerJson("message"))
                            Else
                                shellMsg = "JavaScript execution failed without an error message."
                            End If
                            Err.Raise ERR_ACTION_FAILED, "BiDi:JSError:" & methodName, shellMsg

                        Case "ok"
                            If Not innerJson.Exists("value") Then
                                Err.Raise ERR_BIDI_PROTOCOL, "BiDi:UnwrapSafetyShell:" & methodName, _
                                    "Safety Shell protocol violation: status='ok' without value."
                            End If
                            Call AssignValue(resultObj, "value", innerJson("value"))

                        Case Else
                            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:UnwrapSafetyShell:" & methodName, _
                                "Safety Shell protocol violation: unknown status '" & shellStatus & "'."
                    End Select
                End If
            End If
        End If
    End If

    If Not isWrapped Then
        If VarType(rawVal) = vbEmpty Then
            If InStr(1, methodName, "script.", vbTextCompare) > 0 Then
                Dim resultType As String
                resultType = GetPathString(json, "result.result.type")

                Select Case resultType
                    Case "undefined", "null"
                    Case ""
                        Dim hasScriptId As String: hasScriptId = GetPathString(json, "result.script")
                        Dim hasRealms As String:   hasRealms = GetPathString(json, "result.realms.0.realm")

                        If hasScriptId = "" And hasRealms = "" Then
                            Err.Raise ERR_BIDI_PROTOCOL, "BiDi:UnwrapSafetyShell:" & methodName, _
                                "Structural failure: No recognizable result or metadata in script response."
                        End If
                    Case Else
                        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:UnwrapSafetyShell:" & methodName, _
                            "Protocol violation: Result type '" & resultType & "' reported without value."
                End Select
            End If
        End If

        Call AssignValue(resultObj, "value", rawVal)
    End If

    resultObj("status") = "ok"
    Set UnwrapSafetyShell = resultObj
End Function

Private Sub AssignValue(ByRef dic As Dictionary, ByVal key As String, ByRef val As Variant)
    If IsObject(val) Then
        Set dic(key) = val
    Else
        dic(key) = val
    End If
End Sub

Private Function ElementLocatorKindName(ByVal locatorKind As ElementLocatorKind) As String
    Select Case locatorKind
        Case ElementLocatorXPath
            ElementLocatorKindName = "XPath"
        Case ElementLocatorShadowXPath
            ElementLocatorKindName = "ShadowXPath"
        Case Else
            ElementLocatorKindName = "Unknown"
    End Select
End Function


' Centralizes element lookup while keeping locator-specific logic isolated.
Private Function ResolveElementSharedId(ByVal locatorKind As ElementLocatorKind, _
                                        ByVal locator As Variant, _
                                        ByVal contextId As String, _
                                        ByVal searchTimeoutMs As Long, _
                                        ByVal callerName As String, _
                                        Optional ByVal required As Boolean = True, _
                                        Optional ByVal preferVisible As Boolean = False) As String
    ' preferVisible changes only the final candidate choice; traversal order is unchanged.
    Select Case locatorKind
        Case ElementLocatorXPath
            If VarType(locator) <> vbString Then
                Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                          "XPath locator must be a String."
            End If

            ResolveElementSharedId = ResolveXPathSharedId( _
                CStr(locator), contextId, searchTimeoutMs, callerName, required, preferVisible)

        Case ElementLocatorShadowXPath
            ResolveElementSharedId = ResolveShadowElementSharedId( _
                locator, contextId, searchTimeoutMs, callerName, required, preferVisible)

        Case Else
            Err.Raise ERR_ACTION_FAILED, "BiDi:" & callerName, _
                      "Unsupported element locator kind: " & CStr(locatorKind)
    End Select
End Function

Private Function ResolveXPathSharedId(ByVal xpath As String, _
                                      ByVal contextId As String, _
                                      ByVal timeoutMs As Long, _
                                      ByVal methodName As String, _
                                      Optional ByVal required As Boolean = True, _
                                      Optional ByVal preferVisible As Boolean = False) As String
    Dim sid As String
    Dim targetCtx As String

    If InStr(xpath, Chr$(0)) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & methodName, _
                  "XPath contains null byte (Chr$(0)) which would corrupt the WebSocket message. Sanitize input before calling."
    End If

    Dim vTimeout As Long
    If timeoutMs = 0 Then
        vTimeout = 0
    Else
        vTimeout = SanitizeMs(timeoutMs, "searchTimeoutMs", 10000)
    End If

    If contextId <> "" Then
        targetCtx = contextId
    Else
        targetCtx = UpdateMainContextId()
    End If

    sid = GetFindElementSharedIdByXPath(xpath, vTimeout, targetCtx, preferVisible)

    If Len(sid) = 0 And required Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:" & methodName, _
                  "Element not found within " & IIf(vTimeout = 0, "0 (immediate)", vTimeout) & "ms for XPath: " & xpath
    End If

    ResolveXPathSharedId = sid
End Function

Private Sub PrepareProbeForAction(ByVal contextId As String)
    Dim probe As Dictionary
    Dim isReady As Boolean

    Set probe = QuerySpaProbe(contextId)
    isReady = IsSpaProbeReady(probe)
    If isReady Then MarkProbeKnownReadyForDocument contextId

    If Not isReady Then
        StartSpaIdleProbe contextId
        WaitHeartbeat 150
    ElseIf Not IsProbeFilterCurrent(contextId) Then
        ' A healthy probe can accept new arrays in place. If the lightweight push fails,
        ' use the existing bounded reinjection path, which also refreshes the arrays.
        If Not PushIdleFiltersToProbe(contextId) Then
            StartSpaIdleProbe contextId
            WaitHeartbeat 150
        End If
    End If
End Sub

' SanitizeMs substitutes defaults for non-positive values, applies the minimum polling
' floor, and caps prolonged waits. Exact-zero APIs branch before calling it.
Private Function SanitizeMs(ByVal ms As Long, ByVal argName As String, _
                             ByVal defaultMs As Long, _
                             Optional ByVal minMs As Long = 50) As Long
    Dim vMs As Long: vMs = ms
    
    If vMs <= 0 Then
        If m_debugMode Then
            Debug.Print "BiDi Warning: Invalid value (" & ms & ") for '" & argName & "'. Using default: " & defaultMs
        End If
        vMs = defaultMs
    End If
    If vMs < minMs Then vMs = minMs

    If vMs > 600000 Then vMs = 600000

    SanitizeMs = vMs
End Function

Public Function WaitForUrlStability(Optional ByVal contextId As String = "", _
                                    Optional ByVal stableDurationMs As Long = 500, _
                                    Optional ByVal timeoutMs As Long = 10000) As Boolean

    ' Maintenance (A10-OBS): each poll below passes through CallScript -> ResolveTargetContext,
    ' which drains the async event queue non-blockingly. Re-evaluate A10-OBS if a future
    ' URL-stability refactor removes that per-poll call chain; do not add a drain only for symmetry.

    If stableDurationMs <= 0 Then stableDurationMs = 500
    If timeoutMs <= 0 Then timeoutMs = 10000

    Dim vStableMs As Long: vStableMs = SanitizeMs(stableDurationMs, "stableDurationMs", 500)
    Dim vTimeoutMs As Long: vTimeoutMs = SanitizeMs(timeoutMs, "timeoutMs", 10000)
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)
    Dim startMs As Double: startMs = socket_.nowMs()
    Dim stableStartMs As Double: stableStartMs = socket_.nowMs()
    Dim lastStateKey As String: lastStateKey = ""
    Dim stabilized As Boolean: stabilized = False
    Dim checkJs As String: checkJs = "return window.location.href + '|' + document.readyState;"
    
    Do
        Dim currentResult As String
        currentResult = CStr(GetCleanResult(CallScript(checkJs, Nothing, targetCtx, False, False, vTimeoutMs, _
                                                       Silent:=True, allowAmbiguousRetry:=True)))
        
        Dim isMoving As Boolean
        isMoving = (currentResult <> lastStateKey) Or (Right$(currentResult, 8) <> "complete")
        
        If isMoving Then
            lastStateKey = currentResult
            stableStartMs = socket_.nowMs()
        Else
            If (socket_.nowMs() - stableStartMs) >= CDbl(vStableMs) Then
                stabilized = True
                Exit Do
            End If
        End If
        
        If (socket_.nowMs() - startMs) > CDbl(vTimeoutMs) Then Exit Do
        
        If m_isRecording Then
            WaitHeartbeatBounded 50
        Else
            socket_.YieldExecution 50, True
        End If
    Loop

    WaitForUrlStability = stabilized
End Function

' The Safety Shell bounds how long VBA waits, not how long the browser task runs.
' Promise.race does not cancel the losing task.
Private Function WrapInSafetyShell(ByVal jsBody As String, ByVal timeoutMs As Long) As String
    Dim js As String
    
    js = "async function(){ "
    js = js & "const _t=" & timeoutMs & "; let _la=performance.now(); const hb=()=>{_la=performance.now()}; "
    
    ' _tk must remain an arrow function so jsBody arguments resolve to the outer BiDi
    ' function parameters; a regular function silently breaks all action arguments.
    js = js & "const _tk = async () => { " & jsBody & " }; "
    
    ' The watchdog rejects with a private marker object rather than an Error message token.
    ' User JavaScript may therefore throw Error("VBA_TIMEOUT") without being misclassified.
    js = js & "let _wdTimer; const _wd = new Promise((_,r)=>{ _wdTimer=setInterval(()=>{if(performance.now()-_la>_t){clearInterval(_wdTimer);r({__svbaSafetyTimeout:1})}},100);}); "

    js = js & "try{ const res = await Promise.race([_tk(), _wd]); clearInterval(_wdTimer); return JSON.stringify({status:'ok', value:(typeof res === 'undefined' ? null : res)}); "
    js = js & "}catch(e){ clearInterval(_wdTimer); if(e&&e.__svbaSafetyTimeout===1)return JSON.stringify({status:'timeout'}); "
    js = js & "return JSON.stringify({status:'error', message:(e&&typeof e.message!=='undefined'?String(e.message):String(e))}); } }"

    WrapInSafetyShell = js
End Function

' Event-based manual capture: send each action
' immediately through the already subscribed log.entryAdded event.
' The polling recorder has been removed.
' Input contents are never included; URL evidence is origin + pathname only.
Private Sub StartDiscoveryUserActionPreload()
    If Not m_isRecording Or Not m_captureUserActions Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:StartDiscoveryUserActionPreload", _
                  "StartDiscoveryLog with captureUserActions:=True is required."
    End If
    If Len(m_userActionPreloadScriptId) > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:StartDiscoveryUserActionPreload", _
                  "User-action preload is already installed."
    End If
    If Len(m_recorderTopContextId) = 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:StartDiscoveryUserActionPreload", _
                  "Top recorder browsing context is unresolved."
    End If

    Dim js As String
    js = "function(){try{"
    js = js & "const originalConsole=console,originalInfo=console.info;"
    js = js & "const nativeInfo=originalInfo.bind(originalConsole);"
    js = js & "const key=Symbol.for('seleniumvba.user.action.push');"
    js = js & "if(globalThis[key])return true;"
    js = js & "const cleanup=[];globalThis[key]={dispose:()=>{cleanup.forEach(f=>{try{f()}catch(_){}});delete globalThis[key];}};"
    js = js & "const sessionToken='" & m_actionSessionToken & "';"
    js = js & "    const scrub=s=>String(s==null?'':s).replace(/[\r\n\t|]/g,' ').replace(/\s+/g,' ').trim();"
    js = js & "    const scrubAttr=s=>String(s==null?'':s).replace(/\r/g,'\\r').replace(/\n/g,'\\n').replace(/\t/g,'\\t').replace(/\|/g,'\\u007c');"
    js = js & "    const cut=(s,n)=>s.length>n?s.slice(0,n-3)+'...':s;"
    ' v12: keep U+00A0 visible as the 6-char marker \u00a0 (XPath normalize-space() does not fold it).
    js = js & "    const scrubText=s=>cut(scrub(String(s==null?'':s).replace(/\u00a0/g,'\u0001')),90).replace(/\u0001/g,'\\u00a0');"
    js = js & "    const safeUrl=raw=>{try{const u=new URL(String(raw||''),document.baseURI);"
    js = js & "      if(!/^https?:$/.test(u.protocol))return '[non-http-url]';"
    js = js & "      return cut(scrubAttr(u.origin+u.pathname),120);"
    js = js & "      }catch(_){return '[url]';}};"
    ' v16: class values are cut between names, never inside one. bareClass=true keeps only the attribute
    ' name, as up to v15, so class values can never push ancestors out of the capped line.
    js = js & "    let bareClass=false;"
    js = js & "    const classOf=v=>{const all=v.trim().split(/\s+/),kept=[];let len=0;"
    js = js & "      for(const c of all){if(len+c.length+1>92)break;kept.push(c);len+=c.length+1;}"
    js = js & "      return kept.length?scrubAttr(kept.join(' '))+(kept.length<all.length?' ...':''):null;};"
    js = js & "    const attrValue=(el,a)=>{const n=a.name.toLowerCase(),v=String(a.value||'');"
    js = js & "      if(n==='class')return bareClass||!v.trim()?null:classOf(v);"
    js = js & "      if(n==='value'){"
    js = js & "        if(el.tagName==='INPUT'&&/^(button|submit|reset|image)$/i.test(el.type||''))"
    js = js & "          return cut(scrubAttr(v),96);"
    js = js & "        return '(len='+v.length+')';}"
    js = js & "      if(/^(href|src|action|formaction|poster)$/.test(n))return safeUrl(v);"
    js = js & "      if(n==='data-iso')return /^\d{4}-\d{2}-\d{2}$/.test(v)?v:null;"
    js = js & "      if(/^(data-testid|data-test|data-qa|data-cy)$/.test(n))return cut(scrubAttr(v),96);"
    js = js & "      if(n==='id'||n==='role'||n==='name'||n==='type'||n==='placeholder'||n==='title'||n==='for'||n.startsWith('aria-'))"
    js = js & "        return cut(scrubAttr(v),n==='aria-label'||n==='title'||n==='placeholder'?120:96);"
    js = js & "      return null;};"
    js = js & "    const tag = el => {"
    js = js & "      if (!el || el.nodeType!==1) return '(none)';"
    js = js & "      let out='<'+el.tagName.toLowerCase(), omitted=0;"
    js = js & "      const pri=['id','role','aria-label','name','type','placeholder','title','data-iso','href','for','data-testid','data-test','data-qa','data-cy'];"
    js = js & "      const rank=a=>{const n=a.name.toLowerCase(),i=pri.indexOf(n);if(i>=0)return i;if(n.startsWith('aria-'))return 20;if(/^(?:class|style|jsaction|jscontroller|jsname|jslog|jsmodel|jsdata|data-ved)$/.test(n))return 80;if(n.startsWith('data-'))return 30;return 50;};"
    js = js & "      for (const a of Array.from(el.attributes||[]).sort((x,y)=>rank(x)-rank(y))) {"
    js = js & "        const v=attrValue(el,a);let item=' '+a.name+(v===null?'':'=""'+v.replace(/&/g,'&amp;').replace(/""/g,'&quot;').replace(/</g,'&lt;')+'""');"
    js = js & "        if (a.name==='class' && out.length+item.length>230) item=' class';"
    js = js & "        if (out.length+item.length>230) { omitted++;continue; }"
    js = js & "        out+=item;"
    js = js & "      }"
    js = js & "      return out+'>'+(omitted?' (+'+omitted+' attributes omitted)':'');"
    js = js & "    };"
    js = js & "    const textOf = el => {"
    js = js & "      if (!el || el.nodeType!==1 || el.isContentEditable || /^(INPUT|TEXTAREA|SELECT|SCRIPT|STYLE|NOSCRIPT|TEMPLATE|TITLE|HEAD)$/.test(el.tagName)) return '';"
    js = js & "      const label = el.getAttribute('aria-label');"
    js = js & "      if (label) return scrubText(label);"
    js = js & "      if (el.children && el.children.length>12) return '';"
    js = js & "      return scrubText(el.innerText || el.textContent || '');"
    js = js & "    };"
    js = js & "    const isActionable = el => el && el.nodeType===1 && (/^(BUTTON|A|INPUT|SELECT|TEXTAREA|OPTION)$/.test(el.tagName) || (el.tagName==='LABEL' && !!el.control) || /^(button|link|checkbox|radio|switch|tab|option|treeitem|gridcell|menuitem|menuitemcheckbox|menuitemradio|combobox|textbox|searchbox|slider|spinbutton|listbox)$/i.test((el.getAttribute('role')||'').trim().split(/\s+/)[0]));"
    js = js & "    const pathOf = e => { try {return e.composedPath();} catch (_) {return [e.target];} };"
    ' v12: k/n among same-tag element siblings under the same parent (a ShadowRoot counts as the
    ' parent of its top-level elements); only for elements without an id and only when n > 1.
    js = js & "    const siblingPos = el => { try { if (!el || el.nodeType!==1 || el.id) return ''; const par=el.parentNode; if (!par || !par.children) return '';"
    js = js & "      const same=Array.prototype.filter.call(par.children, x => x.tagName===el.tagName); return same.length>1 ? (same.indexOf(el)+1)+'/'+same.length : ''; } catch (_) {return '';} };"
    js = js & "    const labelControlOf = el => { try {const l=el&&el.closest?el.closest('label'):null;return l?l.control:null;} catch (_) {return null;} };"
    js = js & "    const snap = (e,kind) => {"
    js = js & "      const path=pathOf(e), els=path.filter(x=>x && x.nodeType===1);"
    js = js & "      const target=els[0]||null, found=els.find(isActionable)||null, actionable=found||target;"
    js = js & "      if (!actionable) return null;"
    js = js & "      let shadowHost=null, dialog=null;"
    js = js & "      for (const part of path) {"
    js = js & "        if (!shadowHost && part && part.nodeType===11 && part.host) shadowHost=part.host;"
    js = js & "        if (!dialog && part && part.nodeType===1 && part.getAttribute('role')==='dialog') dialog=part;"
    js = js & "      }"
    js = js & "      const bits=['event='+kind,'target='+tag(target),'actionable='+(found?tag(found):'(none)')];"
    js = js & "      { const sp=siblingPos(found||target); if (sp) bits.push('sibling='+sp); }"
    js = js & "      if (found) { if (textOf(found)) bits.push('text='+textOf(found)); }"
    js = js & "      else if (target && !/^(HTML|BODY)$/.test(target.tagName) && (target.children||[]).length<=3) { const tt=textOf(target); if (tt && tt.length<=60 && !tt.endsWith('...')) bits.push('targetText='+tt); }"
    js = js & "      bits.push('scope='+(shadowHost?'shadow':'document'));"
    js = js & "      if (dialog) bits.push('dialog='+tag(dialog));"
    js = js & "      if (shadowHost) bits.push('shadowHost='+tag(shadowHost));"
    js = js & "      const isPickedSelect=!!target&&target.tagName==='SELECT'&&kind!=='focusin';"
    js = js & "      if (kind==='change' || kind==='focusin' || isPickedSelect) {"
    js = js & "        const input=target;"
    js = js & "        if (input && ('value' in input) && /^(INPUT|SELECT|TEXTAREA)$/.test(input.tagName)) {"
    js = js & "          const value=String(input.value||'');"
    js = js & "          bits.push('valueLen='+String(input.value||'').length);"
    js = js & "          if(isPickedSelect) {"
    js = js & "            const chosen=Array.from(input.selectedOptions||[]);"
    js = js & "            const labels=chosen.slice(0,3).map(o=>cut(scrub(o.label||o.textContent||''),90));"
    js = js & "            if(labels.length) bits.push('selectedText='+cut(labels.join(' ~ '),140));"
    js = js & "            bits.push('selectedCount='+chosen.length);"
    js = js & "            if(chosen.length>3) bits.push('selectedTextTruncated=true');"
    js = js & "          }"
    js = js & "          if (input.type==='checkbox'||input.type==='radio') bits.push('checked='+!!input.checked);"
    js = js & "        }"
    js = js & "      }"
    js = js & "      let children=[];"
    js = js & "      if (found) try {"
    js = js & "        const todo=Array.from(actionable.children||[]).map(el=>({el,depth:1}));"
    js = js & "        let visited=0;"
    js = js & "        while(todo.length && visited<40 && children.length<4) {"
    js = js & "          const node=todo.shift(), child=node.el;visited++;"
    js = js & "          const lbl=child.getAttribute('aria-label')||((child.children.length<3)?textOf(child):'');"
    js = js & "          if (lbl) { const b=bareClass;bareClass=true;children.push(tag(child)+' '+cut(scrub(lbl),65));bareClass=b; }"
    js = js & "          if(node.depth<3)for(const el of Array.from(child.children||[]).slice(0,12))todo.push({el,depth:node.depth+1});"
    js = js & "        }"
    js = js & "      } catch (_) {}"
    js = js & "      if (children.length) bits.push('children='+children.join(' ~ '));"
    js = js & "      let anc=actionable.parentElement, depth=0;"
    js = js & "      while (anc && depth<3) { depth++;bits.push('ancestor'+depth+'='+tag(anc));anc=anc.parentElement; }"
    js = js & "      const line=bits.join(' | ');"
    js = js & "      if (line.length>940 && !bareClass) { bareClass=true; try { return snap(e,kind); } finally { bareClass=false; } }"
    js = js & "      return {t:performance.now(), kind, target, actionable, line:cut(line,940), confirmed:false};"
    js = js & "    };"
    js = js & "    let seq=0,lastPointer=null,lastSelectChange=null,lastLabelClick=null;"
    js = js & "    const seenEvents=new WeakSet();"
    js = js & "    const firstSeen=e=>{if(seenEvents.has(e))return false;seenEvents.add(e);return true;};"
    js = js & "    const emit=(kind,number,line)=>{try{nativeInfo('__SVBA_USER_ACTION__'+"
    js = js & "      JSON.stringify({token:sessionToken,kind:kind,seq:number,line:line||'',url:safeUrl(location.href)}));}catch(_){}};"
    js = js & "    const hookedRoots=new WeakSet();"
    js = js & "    const hookRoots=path=>{for(const root of path){"
    js = js & "      if(!root||root.nodeType!==11||!root.host||hookedRoots.has(root))continue;"
    js = js & "      hookedRoots.add(root);"
    js = js & "      const onShadowChange=e=>{try{"
    js = js & "        hookRoots(pathOf(e));if(!firstSeen(e))return;"
    js = js & "        const item=snap(e,'change');if(item)emit('change',++seq,item.line);"
    js = js & "        const st=pathOf(e)[0];if(st&&st.tagName==='SELECT')lastSelectChange={target:st,t:performance.now()};"
    js = js & "      }catch(_){}};"
    js = js & "      root.addEventListener('change',onShadowChange,true);"
    js = js & "      cleanup.push(()=>root.removeEventListener('change',onShadowChange,true));"
    js = js & "      const onShadowFocus=e=>{try{"
    js = js & "        hookRoots(pathOf(e));if(!firstSeen(e))return;"
    js = js & "        const p=lastPointer,path=pathOf(e);"
    js = js & "        if(p&&performance.now()-p.t<800&&(path.includes(p.target)||path.includes(p.actionable)))return;"
    js = js & "        if(lastLabelClick&&performance.now()-lastLabelClick.t<1000&&path[0]===lastLabelClick.control)return;"
    js = js & "        const item=snap(e,'focusin');if(item)emit('focusin',++seq,item.line);"
    js = js & "      }catch(_){}};"
    js = js & "      root.addEventListener('focusin',onShadowFocus,true);"
    js = js & "      cleanup.push(()=>root.removeEventListener('focusin',onShadowFocus,true));"
    js = js & "    }};"
    js = js & "    emit('installed',0,'');"
    ' Opt-in (captureFrameDomActivity): frame documents also push coalesced DOM mutation bursts.
    ' window!==window.top limits this to iframes; the top document keeps the polled probe.
    If m_captureFrameDom Then
        js = js & "    if(window!==window.top){try{"
        js = js & "      const fdSet=new Set();let fdDropped=0,fdTimer=0,fdN=0,fdStopped=false;"
        js = js & "      const fdPath=el=>{try{const parts=[];let e=el;while(e&&e.nodeType===1){"
        js = js & "        if(e.id){parts.unshift('/*[@id=\''+cut(scrubAttr(e.id),60)+'\']');return '/'+parts.join('');}"
        js = js & "        let i=1,s=e.previousElementSibling;while(s){if(s.tagName===e.tagName)i++;s=s.previousElementSibling;}"
        js = js & "        parts.unshift('/'+e.tagName.toLowerCase()+'['+i+']');e=e.parentElement;}"
        js = js & "        return parts.join('')||'(detached)';}catch(_){return '(path)';}};"
        js = js & "      let fdObs=null;"
        js = js & "      const fdFlush=()=>{fdTimer=0;if(fdStopped)return;if(!fdSet.size&&!fdDropped)return;"
        js = js & "        const items=Array.from(fdSet);fdSet.clear();"
        js = js & "        const line=cut(items.join(' '),860)+' | n='+items.length+(fdDropped?' | dropped='+fdDropped:'');fdDropped=0;"
        js = js & "        emit('dom',++fdN,line);"
        js = js & "        if(fdN>=600){fdStopped=true;try{fdObs.disconnect()}catch(_){}emit('dom',++fdN,'(frame DOM capture stopped: 600 lines for this document)');}};"
        js = js & "      const fdSeen=new WeakSet();"
        js = js & "      const fdWatch=r=>{try{if(!r||fdStopped||fdSeen.has(r))return;fdSeen.add(r);"
        js = js & "        fdObs.observe(r,{childList:true,characterData:true,subtree:true,attributes:true});fdScan(r);}catch(_){}};"
        js = js & "      const fdScan=r=>{try{if(!r||!r.querySelectorAll)return;for(const c of r.querySelectorAll('*')){if(c.shadowRoot)fdWatch(c.shadowRoot);}}catch(_){}};"
        js = js & "      fdObs=new MutationObserver(ms=>{if(fdStopped)return;for(const m of ms){"
        js = js & "        if(m.type==='childList'&&m.addedNodes){for(const a of m.addedNodes){if(a&&a.nodeType===1){if(a.shadowRoot)fdWatch(a.shadowRoot);fdScan(a);}}}"
        js = js & "        const t=(m.type==='characterData')?m.target.parentNode:m.target;if(!t)continue;"
        js = js & "        let entry;if(t.nodeType===11&&t.host){entry='DOM:'+fdPath(t.host)+'::shadow-root';}"
        js = js & "        else if(t.nodeType===1){entry=(m.type==='attributes')?'ATTR:'+fdPath(t)+'['+m.attributeName+']':'DOM:'+fdPath(t);}else continue;"
        js = js & "        if(fdSet.has(entry))continue;if(fdSet.size>=50){fdDropped++;continue;}fdSet.add(entry);}"
        js = js & "        if(!fdTimer)fdTimer=setTimeout(fdFlush,300);});"
        js = js & "      fdObs.observe(document,{childList:true,characterData:true,subtree:true,attributes:true});fdScan(document);"
        ' Shadow roots: the Shadow DOM Unlocker wrapper calls this hook for every attachShadow in this realm
        ' (closed roots are opened by the Unlocker). A separate name keeps __vbaIdleProbe out of frames.
        js = js & "      const fdHookKey=Symbol.for('seleniumvba.frame.dom.shadow');globalThis[fdHookKey]=fdWatch;"
        js = js & "      cleanup.push(()=>{fdStopped=true;try{fdObs.disconnect()}catch(_){}if(fdTimer)clearTimeout(fdTimer);try{if(globalThis[fdHookKey]===fdWatch)delete globalThis[fdHookKey]}catch(_){}});"
        js = js & "    }catch(_){}}"
    End If
    js = js & "    const onDocumentPointer=e=>{try{hookRoots(pathOf(e));"
    js = js & "      if(!firstSeen(e))return;lastSelectChange=null;lastLabelClick=null;"
    js = js & "      const item=snap(e,'pointerdown');if(!item)return;item.seq=++seq;"
    js = js & "      lastPointer=item;emit('pointerdown',item.seq,item.line);"
    js = js & "    }catch(_){}};"
    js = js & "    document.addEventListener('pointerdown',onDocumentPointer,true);"
    js = js & "    cleanup.push(()=>document.removeEventListener('pointerdown',onDocumentPointer,true));"
    js = js & "    const onDocumentClick=e=>{try{hookRoots(pathOf(e));"
    js = js & "      if(!firstSeen(e))return;"
    js = js & "      const p=lastPointer,path=pathOf(e),now=performance.now();"
    js = js & "      if(lastLabelClick&&now-lastLabelClick.t<1000&&path[0]===lastLabelClick.control){lastLabelClick=null;return;}"
    js = js & "      if(lastSelectChange && now-lastSelectChange.t<350 &&"
    js = js & "         path.includes(lastSelectChange.target)){lastSelectChange=null;return;}"
    js = js & "      if(p&&now-p.t<1500&&(path.includes(p.target)||path.includes(p.actionable))){"
    js = js & "        const lc=labelControlOf(p.target);lastLabelClick=(lc&&path[0]!==lc)?{control:lc,t:now}:null;"
    js = js & "        emit('click-confirm',p.seq,'');lastPointer=null;return;}"
    js = js & "      const item=snap(e,'click');if(item)emit('click',++seq,item.line);"
    js = js & "    }catch(_){}};"
    js = js & "    document.addEventListener('click',onDocumentClick,true);"
    js = js & "    cleanup.push(()=>document.removeEventListener('click',onDocumentClick,true));"
    js = js & "    const onDocumentFocus=e=>{try{hookRoots(pathOf(e));"
    js = js & "      if(!firstSeen(e))return;"
    js = js & "      const p=lastPointer,path=pathOf(e);"
    js = js & "      if(p&&performance.now()-p.t<800&&(path.includes(p.target)||path.includes(p.actionable)))return;"
    js = js & "      if(lastLabelClick&&performance.now()-lastLabelClick.t<1000&&path[0]===lastLabelClick.control)return;"
    js = js & "      const item=snap(e,'focusin');if(item)emit('focusin',++seq,item.line);"
    js = js & "    }catch(_){}};"
    js = js & "    document.addEventListener('focusin',onDocumentFocus,true);"
    js = js & "    cleanup.push(()=>document.removeEventListener('focusin',onDocumentFocus,true));"
    js = js & "    const onDocumentChange=e=>{try{hookRoots(pathOf(e));"
    js = js & "      if(!firstSeen(e))return;"
    js = js & "      const item=snap(e,'change');if(item)emit('change',++seq,item.line);"
    js = js & "      if(e.target&&e.target.tagName==='SELECT')"
    js = js & "        lastSelectChange={target:e.target,t:performance.now()};"
    js = js & "    }catch(_){}};"
    js = js & "    document.addEventListener('change',onDocumentChange,true);"
    js = js & "    cleanup.push(()=>document.removeEventListener('change',onDocumentChange,true));"
    js = js & "    globalThis[key].rehook=(keep)=>{try{"
    js = js & "      if(!keep){lastPointer=null;lastSelectChange=null;lastLabelClick=null;}"
    js = js & "      for(const [name,fn] of [['pointerdown',onDocumentPointer],['click',onDocumentClick],"
    js = js & "        ['focusin',onDocumentFocus],['change',onDocumentChange]]) {"
    js = js & "        document.removeEventListener(name,fn,true);document.addEventListener(name,fn,true);"
    js = js & "      }return true;}catch(_){return false;}};"
    js = js & "    globalThis[key].getSeq=()=>seq;"
    ' v15: document.open() erases the four listeners but not a MutationObserver on the document node.
    ' Restore them when the document's own children change; the DCL-based rehook is too late or never
    ' comes when an iframe filled by its parent reports only one domContentLoaded.
    js = js & "    try{const docObs=new MutationObserver(()=>{try{globalThis[key].rehook(true)}catch(_){}});"
    js = js & "      docObs.observe(document,{childList:true});cleanup.push(()=>docObs.disconnect());}catch(_){}"
    js = js & "return true;"
    js = js & "}catch(_){return false;}}"

    Dim params As New Dictionary
    params.Add "functionDeclaration", js
    ' Popup mode registers for all contexts (new tabs/popups have no ID yet); scope is enforced
    ' on receipt in RoutePopupScopedPush. Default mode keeps the top-tree-only registration.
    If Not m_capturePopupActions Then params.Add "contexts", Array(m_recorderTopContextId)
    If m_capturePopupActions Then m_userActionInstallJs = js

    Dim raw As String
    raw = ExecuteBiDiCommand("script.addPreloadScript", params, True, _
                             allowAmbiguousRetry:=False, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False)
    Dim parsed As Object
    Set parsed = ValidateProtocolResponse(raw, "script.addPreloadScript")
    m_userActionPreloadScriptId = RequirePathString(parsed, "result.script", ERR_BIDI_PROTOCOL, _
        "BiDi:StartDiscoveryUserActionPreload", "User-action preload response lacked a script ID.")
    If m_capturePopupActions Then
        PushTimelineLine "[USER-ACTION-ROUTE] preload=installed | scope=top-descendants-and-opened | preloadTargets=all-contexts | filter=parent-or-originalOpener | nativeConsoleInfo=bound | script=" & CStr(USER_ACTION_SCRIPT_VERSION)
    Else
        PushTimelineLine "[USER-ACTION-ROUTE] preload=installed | scope=top-and-descendants | nativeConsoleInfo=bound | script=" & CStr(USER_ACTION_SCRIPT_VERSION)
    End If
    ' Existing documents are not covered retroactively by addPreloadScript.
    ' One-time installation also covers already-open descendant frames.
    On Error Resume Next
    Dim initialFailures As Long
    Dim failedInitialContexts As String
    initialFailures = ApplyDiscoveryActionScriptToContexts(js, False, failedInitialContexts)
    If initialFailures > 0 Then
        PushTimelineLine "[USER-ACTION-ROUTE-WARN] currentContextsNotInstalled=" & CStr(initialFailures)
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub StopDiscoveryUserActionPreload()
    If Len(m_userActionPreloadScriptId) = 0 Then Exit Sub
    Dim errNum As Long, errSource As String, errDesc As String
    Dim removeFailed As Boolean
    If TryRemovePreloadScript(m_userActionPreloadScriptId, False, errNum, errSource, errDesc) Then
        m_userActionPreloadScriptId = vbNullString
    Else
        removeFailed = True
    End If
    ' Detach listeners in live recorder frames even when preload removal failed.
    Dim cleanupErrors As Long
    Dim failedContexts As String
    On Error Resume Next
    cleanupErrors = ApplyDiscoveryActionScriptToContexts(vbNullString, True, failedContexts, m_capturePopupActions)
    If Err.Number <> 0 Then cleanupErrors = cleanupErrors + 1
    Err.Clear
    On Error GoTo 0
    If removeFailed Then
        Err.Raise IIf(errNum <> 0, errNum, ERR_ACTION_FAILED), _
                  "BiDi:StopDiscoveryUserActionPreload", "Failed to remove user-action preload: " & errDesc
    End If
    If cleanupErrors > 0 Then
        Err.Raise ERR_ACTION_FAILED, "BiDi:StopDiscoveryUserActionPreload", _
                  "Could not detach listeners in " & CStr(cleanupErrors) & _
                  " live context(s). Contexts=" & failedContexts
    End If
End Sub

Private Sub CollectDiscoveryActionContextIds(ByVal node As Object, ByRef ids As Collection)
    Dim ctx As String: ctx = GetPathString(node, "context")
    If Len(ctx) > 0 Then ids.Add ctx
    Dim children As Collection: Set children = GetPathObject(node, "children")
    If children Is Nothing Then Exit Sub
    Dim child As Variant
    For Each child In children
        If IsObject(child) Then CollectDiscoveryActionContextIds child, ids
    Next child
End Sub

' Edge: commands addressed to the context of a same-origin window.open(url) popup whose initial
' about:blank window was reused get no response (script.callFunction, locateNodes and
' performActions all time out), while script calls addressed to its window realm answer
' normally. Maintenance calls therefore resolve the window realm on every call (a navigation
' replaces it; m_cachedRealmIds is not used) and fall back to the context target when no
' window realm is listed or getRealms fails.
Private Function TryResolveWindowRealmForContext(ByVal contextId As String, _
                                                 ByRef realmId As String) As Boolean
    realmId = vbNullString
    On Error GoTo failed

    Dim params As New Dictionary
    params.Add "context", contextId
    params.Add "type", "window"

    Dim raw As String
    raw = ExecuteBiDiCommand("script.getRealms", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)

    Dim parsed As Object
    Set parsed = ValidateProtocolResponse(raw, "script.getRealms")

    Dim realms As Collection
    Set realms = GetPathObject(parsed, "result.realms")
    If realms Is Nothing Then Exit Function

    Dim r As Variant
    For Each r In realms
        If IsObject(r) Then
            If StrComp(GetPathString(r, "context"), contextId, vbBinaryCompare) = 0 Then
                realmId = GetPathString(r, "realm")
                If Len(realmId) > 0 Then
                    TryResolveWindowRealmForContext = True
                    Exit Function
                End If
            End If
        End If
    Next r
    Exit Function

failed:
    realmId = vbNullString
    Err.Clear
End Function

' Each user-action maintenance call is best-effort and targets an exact browsing context.
' Bypass CallScript's 30s correlation floor without changing normal browser actions.
' The call is addressed to the context's window realm when one is listed
' (see TryResolveWindowRealmForContext).
Private Function TryCallDiscoveryActionInContext(ByVal contextId As String, _
                                                 ByVal functionDeclaration As String, _
                                                 ByRef failure As String) As Boolean
    failure = vbNullString
    On Error GoTo failed

    Dim target As New Dictionary
    Dim realmId As String
    If TryResolveWindowRealmForContext(contextId, realmId) Then
        target.Add "realm", realmId
    Else
        target.Add "context", contextId
    End If
    Dim params As New Dictionary
    params.Add "functionDeclaration", functionDeclaration
    params.Add "arguments", New Collection
    params.Add "target", target
    params.Add "awaitPromise", False

    Dim raw As String
    raw = ExecuteBiDiCommand("script.callFunction", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)
    Dim parsed As Object
    Set parsed = ValidateProtocolResponse(raw, "script.callFunction")

    ' Install and rehook return Boolean; a protocol success with false is a failure.
    Dim resultValue As Variant
    Assign resultValue, GetPathValue(parsed, "result.result.value")
    If VarType(resultValue) <> vbBoolean Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryCallDiscoveryActionInContext", _
                  "User-action maintenance did not return a Boolean result."
    End If
    If Not CBool(resultValue) Then
        failure = "returned-false"
        Exit Function
    End If
    TryCallDiscoveryActionInContext = True
    Exit Function

failed:
    failure = "Err " & CStr(Err.Number) & ": " & Err.description
    Err.Clear
End Function

' Disposes the observer and returns its last issued seq in the same script call, so no action
' can be numbered between the read and the detach. The page returns -1 when the realm has no
' observer. The answering realm is taken from result.realm because the context may have
' navigated since its pushes were logged. Addressed like TryCallDiscoveryActionInContext.
Private Function TryDisposeUserActionReadSeq(ByVal contextId As String, _
                                             ByRef failure As String) As Boolean
    Const DISPOSE_SEQ_JS As String = _
        "function(){var k=Symbol.for('seleniumvba.user.action.push');var r=globalThis[k];" & _
        "if(!r)return -1;var s=(typeof r.getSeq==='function')?r.getSeq():-2;" & _
        "if(typeof r.dispose==='function')r.dispose();return s;}"
    failure = vbNullString
    On Error GoTo failed

    Dim target As New Dictionary
    Dim realmId As String
    If TryResolveWindowRealmForContext(contextId, realmId) Then
        target.Add "realm", realmId
    Else
        target.Add "context", contextId
    End If
    Dim params As New Dictionary
    params.Add "functionDeclaration", DISPOSE_SEQ_JS
    params.Add "arguments", New Collection
    params.Add "target", target
    params.Add "awaitPromise", False

    Dim raw As String
    raw = ExecuteBiDiCommand("script.callFunction", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)
    Dim parsed As Object
    Set parsed = ValidateProtocolResponse(raw, "script.callFunction")

    Dim seqValue As Variant
    Assign seqValue, GetPathValue(parsed, "result.result.value")
    If IsEmpty(seqValue) Or IsNull(seqValue) Or IsObject(seqValue) Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryDisposeUserActionReadSeq", _
                  "User-action dispose did not return a sequence number."
    End If
    If Not IsNumeric(seqValue) Then
        Err.Raise ERR_BIDI_PROTOCOL, "BiDi:TryDisposeUserActionReadSeq", _
                  "User-action dispose did not return a sequence number."
    End If

    Dim finalSeq As Long: finalSeq = CLng(seqValue)
    Dim answeredRealm As String: answeredRealm = GetPathString(parsed, "result.realm")
    If finalSeq >= 0 And Len(answeredRealm) > 0 Then _
        NoteUserActionFinalSeq answeredRealm, contextId, finalSeq
    TryDisposeUserActionReadSeq = True
    Exit Function

failed:
    failure = "Err " & CStr(Err.Number) & ": " & Err.description
    Err.Clear
End Function

Private Function ApplyDiscoveryActionScriptToContexts(ByVal js As String, _
                                                       ByVal dispose As Boolean, _
                                                       ByRef failedContexts As String, _
                                                       Optional ByVal allLiveContexts As Boolean = False) As Long
    failedContexts = vbNullString
    If Len(m_recorderTopContextId) = 0 Then Exit Function
    Dim treeParams As New Dictionary
    ' allLiveContexts (popup-mode dispose): query every live context, then touch only those
    ' in scope or that sent a push; unrelated tabs are never called.
    If Not allLiveContexts Then treeParams.Add "root", m_recorderTopContextId
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.getTree", treeParams, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)
    Dim parsed As Object: Set parsed = ValidateProtocolResponse(raw, "browsingContext.getTree")
    Dim roots As Collection: Set roots = GetPathObject(parsed, "result.contexts")
    If roots Is Nothing Then Exit Function
    Dim ids As New Collection
    Dim node As Variant
    For Each node In roots
        If IsObject(node) Then CollectDiscoveryActionContextIds node, ids
    Next node
    Dim code As String
    If Not dispose Then code = "function(){return (" & js & ")();}"
    Dim id As Variant
    Dim failure As String
    Dim ok As Boolean
    For Each id In ids
        If allLiveContexts Then
            If Not IsPopupDisposeTarget(CStr(id)) Then GoTo NextApplyContext
        ElseIf m_capturePopupActions And Not dispose Then
            ' Already-open frames of the recorder tree are in scope from the start.
            If Not m_popupScopeAllowed Is Nothing Then m_popupScopeAllowed(CStr(id)) = True
        End If
        If dispose Then
            ok = TryDisposeUserActionReadSeq(CStr(id), failure)
        Else
            ok = TryCallDiscoveryActionInContext(CStr(id), code, failure)
        End If
        If Not ok Then
            ApplyDiscoveryActionScriptToContexts = ApplyDiscoveryActionScriptToContexts + 1
            If Len(failedContexts) > 0 Then failedContexts = failedContexts & ","
            failedContexts = failedContexts & CStr(id)
            If dispose Then
                ' Keep each failed ID visible even if the aggregate warning is truncated.
                PushTimelineLine "[USER-ACTION-CLEANUP-WARN] ctx=" & CStr(id) & _
                                 " | detail=" & CompactBodyDiagnostic(failure)
            Else
                PushTimelineLine "[USER-ACTION-ROUTE-WARN] ctx=" & CStr(id) & _
                                 " | detail=" & CompactBodyDiagnostic(failure)
            End If
        End If
NextApplyContext:
    Next id
End Function

Private Function DiscoveryRehookTargetIsGone(ByVal contextId As String, _
                                             ByRef treeKnown As Boolean) As Boolean
    ' Query the live context tree only after a failed rehook (never per user event).
    ' No inference from error message text; failures to query leave status=failed.
    On Error GoTo TreeUnavailable
    treeKnown = False
    If Len(m_recorderTopContextId) = 0 Then Exit Function
    Dim params As New Dictionary
    params.Add "root", m_recorderTopContextId
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.getTree", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)
    Dim parsed As Object
    Set parsed = ValidateProtocolResponse(raw, "browsingContext.getTree")
    Dim roots As Collection
    Set roots = GetPathObject(parsed, "result.contexts")
    If roots Is Nothing Then Exit Function
    treeKnown = True
    DiscoveryRehookTargetIsGone = Not ContextTreeContainsExactId(roots, contextId)
    Exit Function
TreeUnavailable:
    Err.Clear
End Function

Private Sub RepairDiscoveryActionListeners()
    If Not m_isRecording Or Not m_captureUserActions Then Exit Sub
    If Len(m_userActionPreloadScriptId) = 0 Then Exit Sub
    If m_userActionPendingRebind Is Nothing Then Exit Sub
    If m_userActionPendingRebind.Count = 0 Then Exit Sub

    ' Idempotent rebind: remove and add the four document listeners. This covers
    ' document.open() deleting event handlers while preserving the JS realm and token.
    Const REBIND_JS As String = _
        "var k=Symbol.for('seleniumvba.user.action.push');" & _
        "var r=globalThis[k];" & _
        "return !!(r&&typeof r.rehook==='function'&&r.rehook());"

    Dim ids As Variant: ids = m_userActionPendingRebind.keys
    Dim ctx As Variant
    For Each ctx In ids
        If Not m_userActionPendingRebind.Exists(CStr(ctx)) Then GoTo NextRebindContext
        ' Permit a new-document preload READY to arrive before touching this frame.
        If (socket_.nowMs() - CDbl(m_userActionPendingRebind(CStr(ctx)))) < 300# Then _
            GoTo NextRebindContext
        m_userActionPendingRebind.Remove CStr(ctx)

        Dim ok As Boolean, callError As String
        ok = TryCallDiscoveryActionInContext(CStr(ctx), _
                                             "function(){" & REBIND_JS & "}", callError)
        If ok Then
            m_userActionRebindCount = m_userActionRebindCount + 1
            PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & "s] [USER-ACTION-REHOOK] status=ok | ctx=" & CStr(ctx)
        Else
            Dim treeKnown As Boolean, gone As Boolean, reason As String
            treeKnown = False
            gone = DiscoveryRehookTargetIsGone(CStr(ctx), treeKnown)
            If gone And treeKnown Then
                m_userActionRebindGone = m_userActionRebindGone + 1
                PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & "s] [USER-ACTION-REHOOK] status=gone | ctx=" & CStr(ctx) & _
                                 " | detail=context-not-in-live-tree"
            Else
                m_userActionRebindErrors = m_userActionRebindErrors + 1
                If Len(callError) > 0 Then
                    reason = Left$(Replace(Replace(Replace(callError, "|", "/"), vbCr, " "), vbLf, " "), 150)
                Else
                    reason = "missing-or-unexpected-result"
                End If
                If Not treeKnown Then reason = reason & ";tree-unavailable"
                PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & "s] [USER-ACTION-REHOOK] status=failed | ctx=" & CStr(ctx) & _
                                 " | detail=" & reason
            End If
        End If
NextRebindContext:
    Next ctx
End Sub

Private Sub HandleDiscoveryUserActionPush(ByVal json As Object, ByVal message As String)
    If Not m_isRecording Then Exit Sub
    If Len(m_userActionPreloadScriptId) = 0 Then Exit Sub
    Dim relTime As String
    relTime = Format$((socket_.nowMs() / 1000#) - m_recorderStartTime, "0.00") & "s"
    Dim arrival As String: arrival = EventArrivalSuffix()
    If m_capturePopupActions Then
        If Not RoutePopupScopedPush(json, message, relTime, arrival) Then Exit Sub
    End If
    HandleDiscoveryUserActionPushCore json, message, relTime, arrival, False
End Sub

' relTime/arrival are captured at receipt so a deferred (scope-pending) push keeps its timing.
Private Sub HandleDiscoveryUserActionPushCore(ByVal json As Object, ByVal message As String, _
                                              ByVal relTime As String, ByVal arrival As String, _
                                              ByVal deferred As Boolean)
    On Error GoTo InvalidPayload

    Dim payload As Object
    Set payload = WebJsonConverter.ParseJson(Mid$(message, Len(USER_ACTION_PUSH_PREFIX) + 1))
    If payload Is Nothing Then GoTo InvalidPayload
    If TypeName(payload) <> "Dictionary" Then GoTo InvalidPayload
    If GetPathString(payload, "token") <> m_actionSessionToken Then Exit Sub

    Dim kind As String: kind = GetPathString(payload, "kind")
    If Len(kind) = 0 Then GoTo InvalidPayload
    Dim seqValue As String: seqValue = GetPathString(payload, "seq")
    If Not IsNumeric(seqValue) Then GoTo InvalidPayload
    Dim seq As Long: seq = CLng(seqValue)
    If seq < 0 Then GoTo InvalidPayload

    Dim contextId As String: contextId = GetPathString(json, "params.source.context")
    If Len(contextId) = 0 Then contextId = "(missing)"
    Dim realmId As String: realmId = GetPathString(json, "params.source.realm")
    If Len(realmId) = 0 Then
        realmId = "(missing)"
        m_userActionMissingRealm = m_userActionMissingRealm + 1
    End If

    ' The browser can re-deliver a page's earlier console entries (seen on Edge when Back
    ' restored a page from the back/forward cache). Log each ctx/realm/kind/seq once.
    If realmId <> "(missing)" And Not m_userActionSeenPushKeys Is Nothing Then
        Dim pushKey As String
        pushKey = contextId & "|" & realmId & "|" & kind & "|" & CStr(seq)
        If m_userActionSeenPushKeys.Exists(pushKey) Then
            m_userActionReplayDropped = m_userActionReplayDropped + 1
            ' A re-delivered READY means the browser brought that realm back without a new load
            ' (no [NAV]); make it the live document again and say so on the timeline.
            If kind = "installed" Then NoteUserActionRealmRestored contextId, realmId, payload, relTime, arrival
            Exit Sub
        End If
        m_userActionSeenPushKeys(pushKey) = True
    End If

    If deferred Then arrival = " | scopeDeferred=true" & arrival
    Dim common As String
    common = "realm=" & realmId & " | seq=" & CStr(seq) & " | ctx=" & contextId

    Dim ctxUrlSuffix As String: ctxUrlSuffix = " | ctxUrl=(unobserved)"
    If Not m_userActionContextUrlByContext Is Nothing Then
        If m_userActionContextUrlByContext.Exists(contextId) Then
            ctxUrlSuffix = " | ctxUrl=" & CStr(m_userActionContextUrlByContext(contextId))
        End If
    End If

    Select Case kind
        Case "installed"
            ' The previous realm's ctxUrl is stale until this realm's first DCL.
            ' Never present that stale value in the READY line as a live frame hint.
            If m_userActionLastDclRealmByContext Is Nothing Then
                ctxUrlSuffix = " | ctxUrl=(pending)"
            ElseIf Not m_userActionLastDclRealmByContext.Exists(contextId) Then
                ctxUrlSuffix = " | ctxUrl=(pending)"
            ElseIf StrComp(CStr(m_userActionLastDclRealmByContext(contextId)), _
                           realmId, vbBinaryCompare) <> 0 Then
                ctxUrlSuffix = " | ctxUrl=(pending)"
            End If
            If Len(contextId) > 0 And contextId <> "(missing)" Then
                If Not m_userActionReadyRealmByContext Is Nothing Then
                    If m_userActionReadyRealmByContext.Exists(contextId) Then
                        If StrComp(CStr(m_userActionReadyRealmByContext(contextId)), _
                                   realmId, vbBinaryCompare) <> 0 Then
                            If Not m_userActionPendingRebind Is Nothing Then
                                If m_userActionPendingRebind.Exists(contextId) Then _
                                    m_userActionPendingRebind.Remove contextId
                            End If
                        End If
                    End If
                    m_userActionReadyRealmByContext(contextId) = realmId
                End If
            End If
            m_userActionInstallCount = m_userActionInstallCount + 1
            ReleaseDiscoveryNavPause contextId
            If contextId = m_recorderTopContextId Then _
                m_userActionTopReadyCount = m_userActionTopReadyCount + 1
            PushTimelineLine "[" & relTime & "] [USER-ACTION-READY] " & common & _
                             " | frameUrl=" & NormalizeNavigationDetail(GetPathString(payload, "url")) & _
                             ctxUrlSuffix & arrival
        Case "click-confirm"
            m_userActionConfirmCount = m_userActionConfirmCount + 1
            NoteUserActionConfirmSeq realmId, seq
            PushTimelineLine "[" & relTime & "] [USER-ACTION-CONFIRM] " & common & _
                             " | event=click" & arrival
        Case "pointerdown", "click", "focusin", "change"
            Dim line As String: line = GetPathString(payload, "line")
            If Len(line) = 0 Then GoTo InvalidPayload
            m_userActionCount = m_userActionCount + 1
            NoteUserActionSeq realmId, contextId, seq
            PushTimelineLine "[" & relTime & "] [USER-ACTION] " & common & _
                             " | frameUrl=" & NormalizeNavigationDetail(GetPathString(payload, "url")) & _
                             ctxUrlSuffix & " | " & line & arrival
        Case "dom"
            If Not m_captureFrameDom Then Exit Sub
            Dim domLine As String: domLine = GetPathString(payload, "line")
            If Len(domLine) = 0 Then GoTo InvalidPayload
            m_frameDomPushCount = m_frameDomPushCount + 1
            PushTimelineLine "[" & relTime & "] [SPA-ACT-FRAME] ctx=" & contextId & _
                             " | frameUrl=" & NormalizeNavigationDetail(GetPathString(payload, "url")) & _
                             ctxUrlSuffix & " | " & domLine & arrival
        Case Else
            GoTo InvalidPayload
    End Select
    Exit Sub

InvalidPayload:
    m_userActionParseErrors = m_userActionParseErrors + 1
    Err.Clear
End Sub


' ===== Popup / new-tab action scope (capturePopupActions) =====
' The preload runs in every context, so scope is decided here, on receipt:
'   recorder top context -> its descendant frames -> top-level contexts whose BiDi
'   originalOpener is in scope (noopener links included) -> their frames, and so on.
' Never call the browser from these routines except ResolvePendingPopupPushes, which runs
' only from ProcessRecorderQueue (outside the non-reentrant dispatcher) and from Stop.

Private Sub ResetPopupActionScopeState()
    m_capturePopupActions = False
    Set m_popupScopeAllowed = Nothing
    Set m_popupScopeRejected = Nothing
    Set m_userActionSeenContexts = Nothing
    Set m_popupPending = Nothing
    m_popupScopeOpenedCount = 0
    m_popupDeferredCount = 0
    m_popupDeferredAcceptedCount = 0
    m_popupOutOfScopeDropped = 0
    m_popupUnresolvedDropped = 0
    m_popupPendingOverflow = 0
    m_popupNextResolveMs = 0#
    Set m_popupOpenedContexts = Nothing
    Set m_popupEnsureDue = Nothing
    m_userActionInstallJs = vbNullString
End Sub

' Dispatcher-safe: dictionary/timeline updates only.
Private Sub NotePopupScopeContextCreated(ByVal json As Object, ByVal ctx As String)
    On Error GoTo Done
    If Not m_isRecording Then Exit Sub
    If m_popupScopeAllowed Is Nothing Then Exit Sub
    If m_popupScopeAllowed.Exists(ctx) Then Exit Sub

    Dim parentId As String: parentId = GetPathString(json, "params.parent")
    Dim openerId As String: openerId = GetPathString(json, "params.originalOpener")
    Dim inScope As Boolean
    If Len(parentId) > 0 Then
        inScope = m_popupScopeAllowed.Exists(parentId)
    ElseIf Len(openerId) > 0 Then
        inScope = m_popupScopeAllowed.Exists(openerId)
    End If

    If inScope Then
        AddPopupScopeContext ctx, parentId, openerId, GetPathString(json, "params.url"), True
    Else
        ' STOP tab, user-opened tabs and frames of unrelated tabs land here.
        m_popupScopeRejected(ctx) = True
        FlushPopupPendingForContext ctx, False
    End If
Done:
    Err.Clear
End Sub

Private Sub AddPopupScopeContext(ByVal ctx As String, ByVal parentId As String, _
                                 ByVal openerId As String, ByVal Url As String, _
                                 ByVal fromEvent As Boolean)
    If m_popupScopeAllowed.Exists(ctx) Then Exit Sub
    m_popupScopeAllowed(ctx) = True
    If Not m_popupScopeRejected Is Nothing Then
        If m_popupScopeRejected.Exists(ctx) Then m_popupScopeRejected.Remove ctx
    End If
    If Len(parentId) = 0 Then
        ' Only new top-level contexts are announced; in-scope frames are implied by parent.
        m_popupScopeOpenedCount = m_popupScopeOpenedCount + 1
        If Not m_popupOpenedContexts Is Nothing Then m_popupOpenedContexts(ctx) = True
        PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & _
                         "s] [USER-ACTION-SCOPE] status=added | ctx=" & ctx & _
                         " | via=originalOpener | opener=" & openerId & _
                         " | url=" & NormalizeNavigationDetail(Url) & _
                         " | source=" & IIf(fromEvent, "contextCreated", "getTree") & _
                         IIf(fromEvent, EventArrivalSuffix(), "")
    End If
    FlushPopupPendingForContext ctx, True
End Sub

' Returns True when the push may be handled now. Unknown contexts are held (bounded);
' content of out-of-scope pushes is never logged, only counted.
Private Function RoutePopupScopedPush(ByVal json As Object, ByVal message As String, _
                                      ByVal relTime As String, ByVal arrival As String) As Boolean
    If m_popupScopeAllowed Is Nothing Then
        RoutePopupScopedPush = True
        Exit Function
    End If
    ' Stale/foreign tokens are ignored exactly as the core handler would ignore them.
    If InStr(1, message, """token"":""" & m_actionSessionToken & """", vbBinaryCompare) = 0 Then Exit Function

    Dim ctx As String: ctx = GetPathString(json, "params.source.context")
    If Len(ctx) = 0 Then
        m_popupOutOfScopeDropped = m_popupOutOfScopeDropped + 1
        Exit Function
    End If
    If Not m_userActionSeenContexts Is Nothing Then m_userActionSeenContexts(ctx) = True

    If m_popupScopeAllowed.Exists(ctx) Then
        RoutePopupScopedPush = True
        Exit Function
    End If
    If Not m_popupScopeRejected Is Nothing Then
        If m_popupScopeRejected.Exists(ctx) Then
            m_popupOutOfScopeDropped = m_popupOutOfScopeDropped + 1
            Exit Function
        End If
    End If

    ' Frame DOM pushes are bulky and not actions: never let them occupy the pending queue.
    If InStr(1, message, """kind"":""dom""", vbBinaryCompare) > 0 Then
        m_frameDomUnscopedDropped = m_frameDomUnscopedDropped + 1
        Exit Function
    End If
    If m_popupPending Is Nothing Then Set m_popupPending = New Collection
    If m_popupPending.Count >= POPUP_PENDING_MAX Then
        m_popupPendingOverflow = m_popupPendingOverflow + 1
        NoteUserActionScopeDrop json, message
        Exit Function
    End If
    m_popupPending.Add Array(ctx, json, message, relTime, arrival, socket_.nowMs())
    m_popupDeferredCount = m_popupDeferredCount + 1
End Function

Private Sub FlushPopupPendingForContext(ByVal ctx As String, ByVal Accept As Boolean)
    If m_popupPending Is Nothing Then Exit Sub
    If m_popupPending.Count = 0 Then Exit Sub
    Dim keep As New Collection
    Dim Item As Variant
    For Each Item In m_popupPending
        If StrComp(CStr(Item(0)), ctx, vbBinaryCompare) = 0 Then
            If Accept Then
                m_popupDeferredAcceptedCount = m_popupDeferredAcceptedCount + 1
                HandleDiscoveryUserActionPushCore Item(1), CStr(Item(2)), CStr(Item(3)), CStr(Item(4)), True
            Else
                m_popupOutOfScopeDropped = m_popupOutOfScopeDropped + 1
            End If
        Else
            keep.Add Item
        End If
    Next Item
    Set m_popupPending = keep
End Sub

Private Sub ResolvePendingPopupPushesSafe(ByVal force As Boolean)
    On Error GoTo failed
    ResolvePendingPopupPushes force
    Exit Sub
failed:
    Err.Clear
End Sub

' Settles pushes whose context never produced a decisive contextCreated (event loss,
' tabs that existed before recording). Uses one live browsingContext.getTree.
Private Sub ResolvePendingPopupPushes(ByVal force As Boolean)
    If Not m_isRecording Or Not m_capturePopupActions Then Exit Sub
    If m_popupPending Is Nothing Then Exit Sub
    If m_popupPending.Count = 0 Then Exit Sub

    Dim nowValue As Double: nowValue = socket_.nowMs()
    If Not force Then
        If nowValue < m_popupNextResolveMs Then Exit Sub
        Dim oldest As Variant: oldest = m_popupPending(1)
        If (nowValue - CDbl(oldest(5))) < POPUP_PENDING_RESOLVE_MS Then Exit Sub
    End If
    m_popupNextResolveMs = nowValue + 500#

    Dim parentById As New Dictionary
    Dim openerById As New Dictionary
    Dim urlById As New Dictionary
    Dim treeKnown As Boolean
    treeKnown = TryCollectPopupTree(parentById, openerById, urlById)

    If treeKnown Then
        Dim changed As Boolean
        Dim k As Variant
        Dim pId As String, oId As String
        Dim member As Boolean
        Do
            changed = False
            For Each k In parentById.keys
                If Not m_popupScopeAllowed.Exists(CStr(k)) Then
                    pId = CStr(parentById(k))
                    oId = CStr(openerById(k))
                    member = False
                    If Len(pId) > 0 Then
                        member = m_popupScopeAllowed.Exists(pId)
                    ElseIf Len(oId) > 0 Then
                        member = m_popupScopeAllowed.Exists(oId)
                    End If
                    If member Then
                        AddPopupScopeContext CStr(k), pId, oId, CStr(urlById(k)), False
                        changed = True
                    End If
                End If
            Next k
        Loop While changed
    End If

    Dim keep As New Collection
    Dim Item As Variant
    Dim ctx As String
    For Each Item In m_popupPending
        ctx = CStr(Item(0))
        If m_popupScopeAllowed.Exists(ctx) Then
            m_popupDeferredAcceptedCount = m_popupDeferredAcceptedCount + 1
            HandleDiscoveryUserActionPushCore Item(1), CStr(Item(2)), CStr(Item(3)), CStr(Item(4)), True
        ElseIf treeKnown And parentById.Exists(ctx) Then
            ' Live but not related to the recorder tree: decided out of scope.
            m_popupScopeRejected(ctx) = True
            m_popupOutOfScopeDropped = m_popupOutOfScopeDropped + 1
        ElseIf force Or (nowValue - CDbl(Item(5))) >= POPUP_PENDING_GIVEUP_MS Then
            ' Context already gone (or tree unavailable): membership cannot be proven.
            m_popupUnresolvedDropped = m_popupUnresolvedDropped + 1
            NoteUserActionScopeDrop Item(1), CStr(Item(2))
        Else
            keep.Add Item
        End If
    Next Item
    Set m_popupPending = keep
End Sub

Private Function TryCollectPopupTree(ByVal parentById As Dictionary, _
                                     ByVal openerById As Dictionary, _
                                     ByVal urlById As Dictionary) As Boolean
    On Error GoTo Unavailable
    Dim params As New Dictionary
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.getTree", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)
    Dim parsed As Object: Set parsed = ValidateProtocolResponse(raw, "browsingContext.getTree")
    Dim roots As Collection: Set roots = GetPathObject(parsed, "result.contexts")
    If roots Is Nothing Then Exit Function
    Dim node As Variant
    For Each node In roots
        If IsObject(node) Then CollectPopupTreeNode node, vbNullString, parentById, openerById, urlById
    Next node
    TryCollectPopupTree = True
    Exit Function
Unavailable:
    Err.Clear
End Function

Private Sub CollectPopupTreeNode(ByVal node As Object, ByVal parentId As String, _
                                 ByVal parentById As Dictionary, _
                                 ByVal openerById As Dictionary, _
                                 ByVal urlById As Dictionary)
    Dim ctx As String: ctx = GetPathString(node, "context")
    If Len(ctx) = 0 Then Exit Sub
    parentById(ctx) = parentId
    openerById(ctx) = GetPathString(node, "originalOpener")
    urlById(ctx) = GetPathString(node, "url")
    Dim children As Collection: Set children = GetPathObject(node, "children")
    If children Is Nothing Then Exit Sub
    Dim child As Variant
    For Each child In children
        If IsObject(child) Then CollectPopupTreeNode child, ctx, parentById, openerById, urlById
    Next child
End Sub

' Dispatcher-safe: schedule only. A popup written by window.open('') + document.write may
' never run the preload (initial about:blank) and document.open() erases listeners.
Private Sub NotePopupDocumentLoaded(ByVal ctx As String)
    If Len(ctx) = 0 Then Exit Sub
    If m_popupOpenedContexts Is Nothing Or m_popupEnsureDue Is Nothing Then Exit Sub
    If Not m_popupOpenedContexts.Exists(ctx) Then Exit Sub
    m_popupEnsureDue(ctx) = socket_.nowMs() + POPUP_ENSURE_DELAY_MS
End Sub

Private Sub EnsurePopupObserversDueSafe()
    On Error GoTo failed
    EnsurePopupObserversDue
    Exit Sub
failed:
    Err.Clear
End Sub

' Idempotent: rehook when the observer exists in the realm, install when it does not.
' Runs outside the dispatcher (ProcessRecorderQueue, manual pump only).
Private Sub EnsurePopupObserversDue()
    If Not m_isRecording Or Not m_capturePopupActions Then Exit Sub
    If m_popupEnsureDue Is Nothing Then Exit Sub
    If m_popupEnsureDue.Count = 0 Then Exit Sub
    If Len(m_userActionInstallJs) = 0 Or Len(m_userActionPreloadScriptId) = 0 Then Exit Sub

    Dim nowValue As Double: nowValue = socket_.nowMs()
    Dim ensureJs As String
    ensureJs = "function(){var k=Symbol.for('seleniumvba.user.action.push');var r=globalThis[k];" & _
               "if(r&&typeof r.rehook==='function')return r.rehook(true);return (" & m_userActionInstallJs & ")();}"
    Dim ids As Variant: ids = m_popupEnsureDue.keys
    Dim ctx As Variant
    Dim ok As Boolean, failure As String
    For Each ctx In ids
        If m_popupEnsureDue.Exists(CStr(ctx)) Then
            If nowValue >= CDbl(m_popupEnsureDue(CStr(ctx))) Then
                m_popupEnsureDue.Remove CStr(ctx)
                failure = vbNullString
                ok = TryCallDiscoveryActionInContext(CStr(ctx), ensureJs, failure)
                PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & _
                                 "s] [USER-ACTION-SCOPE] status=" & IIf(ok, "ensured", "ensure-failed") & _
                                 " | ctx=" & CStr(ctx) & _
                                 IIf(ok, "", " | detail=" & CompactBodyDiagnostic(failure))
            End If
        End If
    Next ctx
End Sub

' Popup-mode dispose touches only contexts in scope or that actually ran the observer.
Private Function IsPopupDisposeTarget(ByVal ctx As String) As Boolean
    If Not m_popupScopeAllowed Is Nothing Then
        If m_popupScopeAllowed.Exists(ctx) Then
            IsPopupDisposeTarget = True
            Exit Function
        End If
    End If
    If Not m_userActionSeenContexts Is Nothing Then
        IsPopupDisposeTarget = m_userActionSeenContexts.Exists(ctx)
    End If
End Function

' Called when a READY is re-delivered for an already logged realm: on Edge this happens when
' Back/Forward restores a page from the back/forward cache, which emits no load events.
Private Sub NoteUserActionRealmRestored(ByVal contextId As String, ByVal realmId As String, _
                                        ByVal payload As Object, ByVal relTime As String, _
                                        ByVal arrival As String)
    On Error GoTo Done
    ReleaseDiscoveryNavPause contextId
    If Not m_userActionReadyRealmByContext Is Nothing Then m_userActionReadyRealmByContext(contextId) = realmId
    If Not m_userActionLastDclRealmByContext Is Nothing Then m_userActionLastDclRealmByContext(contextId) = realmId
    If Not m_userActionPendingRebind Is Nothing Then
        If m_userActionPendingRebind.Exists(contextId) Then m_userActionPendingRebind.Remove contextId
    End If
    Dim restoredUrl As String: restoredUrl = "(unobserved)"
    If Not m_userActionCtxUrlByRealm Is Nothing Then
        If m_userActionCtxUrlByRealm.Exists(realmId) Then restoredUrl = CStr(m_userActionCtxUrlByRealm(realmId))
    End If
    If Not m_userActionContextUrlByContext Is Nothing Then
        If restoredUrl = "(unobserved)" Then
            If m_userActionContextUrlByContext.Exists(contextId) Then m_userActionContextUrlByContext.Remove contextId
        Else
            m_userActionContextUrlByContext(contextId) = restoredUrl
        End If
    End If
    PushTimelineLine "[" & relTime & "] [USER-ACTION-RESTORED] realm=" & realmId & " | ctx=" & contextId & _
                     " | frameUrl=" & NormalizeNavigationDetail(GetPathString(payload, "url")) & _
                     " | ctxUrl=" & restoredUrl & " | note=page shown again without a new load (Back/Forward cache)" & arrival
Done:
    Err.Clear
End Sub

' ===== v13: per-realm action sequence checks =====
' The observer numbers pointerdown/click/focusin/change pushes 1,2,3... per realm (click-confirm
' reuses the pointerdown seq). Re-delivered pushes are dropped by the seen-key check before they
' reach NoteUserActionSeq, so a Back/Forward cache restore does not disturb the numbering, and
' rehook keeps the same closure, so no baseline reset is needed. Gaps are judged only at Stop,
' so out-of-order delivery cannot produce a false gap. A gap shows that a push was lost; it does
' not show why.
Private Sub ResetUserActionSeqState(ByVal create As Boolean)
    If create Then
        Set m_userActionSeqReceived = New Dictionary
        Set m_userActionSeqMax = New Dictionary
        Set m_userActionSeqCtx = New Dictionary
        Set m_userActionSeqDropped = New Dictionary
        Set m_userActionConfirmSeqs = New Dictionary
        Set m_userActionFinalSeq = New Dictionary
        Set m_userActionFinalCtx = New Dictionary
    Else
        Set m_userActionSeqReceived = Nothing
        Set m_userActionSeqMax = Nothing
        Set m_userActionSeqCtx = Nothing
        Set m_userActionSeqDropped = Nothing
        Set m_userActionConfirmSeqs = Nothing
        Set m_userActionFinalSeq = Nothing
        Set m_userActionFinalCtx = Nothing
    End If
    m_userActionGapNumbers = 0
    m_userActionScopeDroppedNumbers = 0
    m_userActionConfirmOrphans = 0
    m_userActionSeqEndChecked = 0
    m_userActionSeqEndUnverified = 0
End Sub

Private Sub NoteUserActionSeq(ByVal realmId As String, ByVal contextId As String, ByVal seq As Long)
    If m_userActionSeqReceived Is Nothing Then Exit Sub
    If realmId = "(missing)" Or seq <= 0 Then Exit Sub

    Dim got As Dictionary
    If m_userActionSeqReceived.Exists(realmId) Then
        Set got = m_userActionSeqReceived(realmId)
    Else
        Set got = New Dictionary
        m_userActionSeqReceived.Add realmId, got
    End If
    got(CStr(seq)) = True

    If m_userActionSeqMax.Exists(realmId) Then
        If seq > CLng(m_userActionSeqMax(realmId)) Then m_userActionSeqMax(realmId) = seq
    Else
        m_userActionSeqMax(realmId) = seq
    End If
    m_userActionSeqCtx(realmId) = contextId
End Sub

Private Sub NoteUserActionConfirmSeq(ByVal realmId As String, ByVal seq As Long)
    If m_userActionConfirmSeqs Is Nothing Then Exit Sub
    If realmId = "(missing)" Or seq <= 0 Then Exit Sub
    m_userActionConfirmSeqs(realmId & "|" & CStr(seq)) = True
End Sub

' A numbered push the recorder itself discarded while deciding popup scope. Only the realm and
' seq are kept; the push content is never logged.
Private Sub NoteUserActionScopeDrop(ByVal json As Object, ByVal message As String)
    On Error GoTo Done
    If m_userActionSeqDropped Is Nothing Then Exit Sub
    Dim realmId As String: realmId = GetPathString(json, "params.source.realm")
    If Len(realmId) = 0 Then Exit Sub

    Dim payload As Object
    Set payload = WebJsonConverter.ParseJson(Mid$(message, Len(USER_ACTION_PUSH_PREFIX) + 1))
    If payload Is Nothing Then Exit Sub
    If GetPathString(payload, "token") <> m_actionSessionToken Then Exit Sub
    Select Case GetPathString(payload, "kind")
        Case "pointerdown", "click", "focusin", "change"
        Case Else
            Exit Sub
    End Select

    Dim seqText As String: seqText = GetPathString(payload, "seq")
    If Not IsNumeric(seqText) Then Exit Sub
    m_userActionSeqDropped(realmId & "|" & CStr(CLng(seqText))) = True
Done:
    Err.Clear
End Sub

Private Sub NoteUserActionFinalSeq(ByVal realmId As String, ByVal contextId As String, _
                                   ByVal finalSeq As Long)
    If m_userActionFinalSeq Is Nothing Then Exit Sub
    m_userActionFinalSeq(realmId) = finalSeq
    m_userActionFinalCtx(realmId) = contextId
End Sub

' Dispose also reaches contexts that only sent out-of-scope pushes (popup mode), such as the
' STOP tab. Their pushes were discarded on purpose, so their final seq is not a loss signal.
Private Function UserActionFinalInScope(ByVal realmId As String) As Boolean
    If Not m_capturePopupActions Then
        UserActionFinalInScope = True
        Exit Function
    End If
    If m_popupScopeAllowed Is Nothing Then Exit Function
    If Not m_userActionFinalCtx.Exists(realmId) Then Exit Function
    UserActionFinalInScope = m_popupScopeAllowed.Exists(CStr(m_userActionFinalCtx(realmId)))
End Function

Private Sub EmitUserActionGapLine(ByVal realmId As String, ByVal ctxText As String, _
                                  ByVal fromSeq As Long, ByVal toSeq As Long, _
                                  ByVal reason As String, ByVal isTail As Boolean, _
                                  ByVal maxReceived As Long, ByVal finalSeq As Long, _
                                  ByRef linesOut As Long, ByRef linesOmitted As Long)
    Const MAX_GAP_LINES As Long = 50
    If linesOut >= MAX_GAP_LINES Then
        linesOmitted = linesOmitted + 1
        Exit Sub
    End If

    Dim rangeText As String
    If fromSeq = toSeq Then rangeText = CStr(fromSeq) Else rangeText = CStr(fromSeq) & ".." & CStr(toSeq)

    If isTail Then
        PushTimelineLine "[end] [USER-ACTION-SEQ-END] realm=" & realmId & " | ctx=" & ctxText & _
                         " | receivedMax=" & CStr(maxReceived) & " | finalSeq=" & CStr(finalSeq) & _
                         " | missing=" & rangeText & " | status=gap | reason=" & reason
    Else
        PushTimelineLine "[end] [USER-ACTION-GAP] realm=" & realmId & " | ctx=" & ctxText & _
                         " | missing=" & rangeText & " | reason=" & reason
    End If
    linesOut = linesOut + 1
End Sub

Private Sub EmitUserActionMissingRanges(ByVal realmId As String, ByVal ctxText As String, _
                                        ByVal fromSeq As Long, ByVal toSeq As Long, _
                                        ByVal got As Dictionary, ByVal isTail As Boolean, _
                                        ByVal maxReceived As Long, ByVal finalSeq As Long, _
                                        ByRef linesOut As Long, ByRef linesOmitted As Long)
    Const MAX_SCAN As Long = 100000
    If toSeq < fromSeq Then Exit Sub
    If toSeq - fromSeq > MAX_SCAN Then toSeq = fromSeq + MAX_SCAN

    Dim s As Long, runStart As Long, runReason As String, reason As String
    Dim present As Boolean
    For s = fromSeq To toSeq + 1
        reason = vbNullString
        If s <= toSeq Then
            present = False
            If Not got Is Nothing Then present = got.Exists(CStr(s))
            If Not present Then
                If m_userActionSeqDropped.Exists(realmId & "|" & CStr(s)) Then
                    reason = "scope-dropped"
                    m_userActionScopeDroppedNumbers = m_userActionScopeDroppedNumbers + 1
                Else
                    reason = "unaccounted"
                    m_userActionGapNumbers = m_userActionGapNumbers + 1
                End If
            End If
        End If

        If StrComp(reason, runReason, vbBinaryCompare) <> 0 Then
            If runStart > 0 Then
                EmitUserActionGapLine realmId, ctxText, runStart, s - 1, runReason, isTail, _
                                      maxReceived, finalSeq, linesOut, linesOmitted
            End If
            If Len(reason) > 0 Then runStart = s Else runStart = 0
            runReason = reason
        End If
    Next s
End Sub

Private Sub FinalizeUserActionSeqChecks()
    If m_userActionSeqMax Is Nothing Then Exit Sub

    Dim realms As New Dictionary
    Dim k As Variant
    For Each k In m_userActionSeqMax.keys
        realms(CStr(k)) = True
    Next k
    For Each k In m_userActionFinalSeq.keys
        If UserActionFinalInScope(CStr(k)) Then realms(CStr(k)) = True
    Next k

    Dim linesOut As Long, linesOmitted As Long
    Dim realmKey As Variant
    For Each realmKey In realms.keys
        Dim realmId As String: realmId = CStr(realmKey)
        Dim maxReceived As Long: maxReceived = 0
        If m_userActionSeqMax.Exists(realmId) Then maxReceived = CLng(m_userActionSeqMax(realmId))

        Dim got As Dictionary: Set got = Nothing
        If m_userActionSeqReceived.Exists(realmId) Then Set got = m_userActionSeqReceived(realmId)

        Dim ctxText As String: ctxText = "(unknown)"
        If m_userActionSeqCtx.Exists(realmId) Then
            ctxText = CStr(m_userActionSeqCtx(realmId))
        ElseIf m_userActionFinalCtx.Exists(realmId) Then
            ctxText = CStr(m_userActionFinalCtx(realmId))
        End If

        ' Inside the logged range: numbers below the highest logged seq that never arrived.
        EmitUserActionMissingRanges realmId, ctxText, 1, maxReceived - 1, got, False, _
                                    maxReceived, 0, linesOut, linesOmitted

        If m_userActionFinalSeq.Exists(realmId) Then
            Dim finalSeq As Long: finalSeq = CLng(m_userActionFinalSeq(realmId))
            If maxReceived > 0 Or finalSeq > 0 Then
                m_userActionSeqEndChecked = m_userActionSeqEndChecked + 1
                EmitUserActionMissingRanges realmId, ctxText, maxReceived + 1, finalSeq, got, True, _
                                            maxReceived, finalSeq, linesOut, linesOmitted
            End If
        ElseIf maxReceived > 0 Then
            ' Realm navigated away, closed, or its dispose failed: tail loss is unknown, not zero.
            m_userActionSeqEndUnverified = m_userActionSeqEndUnverified + 1
        End If
    Next realmKey

    For Each k In m_userActionConfirmSeqs.keys
        Dim sep As Long: sep = InStrRev(CStr(k), "|")
        Dim confirmRealm As String: confirmRealm = Left$(CStr(k), sep - 1)
        Dim confirmSeq As String: confirmSeq = Mid$(CStr(k), sep + 1)
        Dim seen As Boolean: seen = False
        If m_userActionSeqReceived.Exists(confirmRealm) Then
            seen = m_userActionSeqReceived(confirmRealm).Exists(confirmSeq)
        End If
        If Not seen Then
            m_userActionConfirmOrphans = m_userActionConfirmOrphans + 1
            If linesOut < 50 Then
                PushTimelineLine "[end] [USER-ACTION-CONFIRM-ORPHAN] realm=" & confirmRealm & _
                                 " | seq=" & confirmSeq & " | note=click confirm arrived but its pointerdown did not"
                linesOut = linesOut + 1
            Else
                linesOmitted = linesOmitted + 1
            End If
        End If
    Next k

    If linesOmitted > 0 Then
        PushTimelineLine "[end] [USER-ACTION-GAP] ... " & CStr(linesOmitted) & _
                         " more gap/orphan line(s) omitted; totals are in [USER-ACTION-STATS]"
    End If
End Sub

Private Sub AppendUserActionStats()
    If Not m_captureUserActions Then Exit Sub
    FinalizeUserActionSeqChecks
    If m_userActionTopReadyCount = 0 Then
        PushTimelineLine "[USER-ACTION-ROUTE-SILENT] reason=top-installed-not-observed | " & _
                         "scope=recorder-top | note=possible-silent-console-or-no-install"
    End If
    PushTimelineLine "[end] [USER-ACTION-STATS] captured=" & CStr(m_userActionCount) & _
                     " | confirms=" & CStr(m_userActionConfirmCount) & _
                     " | installs=" & CStr(m_userActionInstallCount) & _
                     " | topReady=" & CStr(m_userActionTopReadyCount) & _
                     " | missingRealm=" & CStr(m_userActionMissingRealm) & _
                     " | parseErrors=" & CStr(m_userActionParseErrors) & _
                     " | rehooks=" & CStr(m_userActionRebindCount) & _
                     " | rehookErrors=" & CStr(m_userActionRebindErrors) & _
                     " | rehookGone=" & CStr(m_userActionRebindGone) & _
                     " | cleanupWarnings=" & CStr(m_userActionCleanupWarnings) & _
                     " | replayDropped=" & CStr(m_userActionReplayDropped) & _
                     " | gapNumbers=" & CStr(m_userActionGapNumbers) & _
                     " | scopeDroppedNumbers=" & CStr(m_userActionScopeDroppedNumbers) & _
                     " | confirmOrphans=" & CStr(m_userActionConfirmOrphans) & _
                     " | seqEndChecked=" & CStr(m_userActionSeqEndChecked) & _
                     " | seqEndUnverified=" & CStr(m_userActionSeqEndUnverified)
    If m_captureFrameDom Then
        PushTimelineLine "[end] [FRAME-DOM-STATS] lines=" & CStr(m_frameDomPushCount) & _
                         " | unscopedDropped=" & CStr(m_frameDomUnscopedDropped)
    End If
    If m_capturePopupActions Then
        Dim scopeCount As Long
        If Not m_popupScopeAllowed Is Nothing Then scopeCount = m_popupScopeAllowed.Count
        Dim stillPending As Long
        If Not m_popupPending Is Nothing Then stillPending = m_popupPending.Count
        PushTimelineLine "[end] [USER-ACTION-SCOPE-STATS] scopeContexts=" & CStr(scopeCount) & _
                         " | openedContexts=" & CStr(m_popupScopeOpenedCount) & _
                         " | deferred=" & CStr(m_popupDeferredCount) & _
                         " | deferredAccepted=" & CStr(m_popupDeferredAcceptedCount) & _
                         " | outOfScopeDropped=" & CStr(m_popupOutOfScopeDropped) & _
                         " | unresolvedDropped=" & CStr(m_popupUnresolvedDropped) & _
                         " | pendingOverflow=" & CStr(m_popupPendingOverflow) & _
                         " | pendingAtEnd=" & CStr(stillPending)
    End If
End Sub

Private Sub HandleDiscoveryStopTabPush(ByVal json As Object, ByVal message As String)
    If Not m_isRecording Then Exit Sub
    If Len(m_discoveryStopTabContextId) = 0 Then Exit Sub
    If m_discoveryStopRequested Then Exit Sub
    If StrComp(GetPathString(json, "params.source.context"), _
               m_discoveryStopTabContextId, vbBinaryCompare) <> 0 Then Exit Sub
    If StrComp(message, DISCOVERY_STOP_PUSH_PREFIX & m_discoveryStopTabToken, _
               vbBinaryCompare) <> 0 Then Exit Sub
    m_discoveryStopRequested = True
    PushTimelineLine "[" & Format$(RecorderRelativeSeconds(), "0.00") & _
                     "s] [DISCOVERY-STOP] source=control-tab | ctx=" & _
                     m_discoveryStopTabContextId & EventArrivalSuffix()
End Sub

Private Sub HandleConsoleLog(ByVal json As Object)
    ' Do not add blanket OERN here; missing paths are already handled and other errors matter.
    Dim text As String: text = GetPathString(json, "params.text")

    If Left$(text, Len(USER_ACTION_PUSH_PREFIX)) = USER_ACTION_PUSH_PREFIX Then
        HandleDiscoveryUserActionPush json, text
        Exit Sub
    End If
    If Left$(text, Len(DISCOVERY_STOP_PUSH_PREFIX)) = DISCOVERY_STOP_PUSH_PREFIX Then
        HandleDiscoveryStopTabPush json, text
        Exit Sub
    End If

    If InStr(text, "BiDi-AutoClicker") > 0 Then
        Debug.Print ">>> [BROWSER] " & text
    End If
End Sub

Public Sub Shutdown(Optional ByVal ForceClose As Boolean = True)
    ' Explicit callers and Class_Terminate share this path. Once cleanup completes, a later
    ' destructor call must not repeat session teardown or emit a second completion line.
    If m_shutdownCompleted Then Exit Sub
    If socket_ Is Nothing Then
        m_shutdownCompleted = True
        Exit Sub
    End If

    If Len(m_userActionPreloadScriptId) > 0 Then
        On Error Resume Next
        StopDiscoveryUserActionPreload
        On Error GoTo 0
    End If

    ' Teardown is best-effort and may legitimately run on a degraded session; release the
    ' continuity guard so cleanup commands can still use the communicator's recovery path.
    m_boundConnectionGeneration = 0

    ' Shutdown is teardown, not a competing capture operation. If a host interruption or a
    ' re-entrant teardown leaves an exclusive owner active, abandon that transaction and continue
    ' cleanup rather than blocking the only path that can release browser-side residual state.
    ' ClearState remains guarded because it is not teardown and must not erase a live capture.
    On Error Resume Next
    AbandonExclusiveCaptureForShutdownBestEffort
    ' An armed dialog answer and its prompt text never outlive the session.
    socket_.DisarmUserPromptAnswer

    ' Shutdown is best-effort from this point; cleanup must continue even after detach or
    ' close failure.

    ' AutoClicker preload scripts are session-side state. Remove every tracked active registration
    ' and leave a higher-generation inert suppressor before the socket is detached/closed. This also
    ' contains any older preload whose addPreloadScript response was lost and whose ID is unknown.
    Dim autoClickerCleanupFailures As Long
    autoClickerCleanupFailures = ReleaseAllAutoClickersBestEffort()
    If autoClickerCleanupFailures > 0 And m_debugMode Then
        Debug.Print "BiDi CRITICAL: Shutdown could not confirm cleanup of " & _
                    CStr(autoClickerCleanupFailures) & " AutoClicker cleanup/containment operation(s)."
    End If

    ' Shadow Unlocker is also preload/browser-realm state. Remove the tracked preload, restore
    ' Element.prototype.attachShadow in current realms, and contain any ambiguous orphan.
    Dim shadowCleanupFailures As Long
    shadowCleanupFailures = ReleaseGlobalShadowUnlockerBestEffort()
    If shadowCleanupFailures > 0 And m_debugMode Then
        Debug.Print "BiDi CRITICAL: Shutdown could not confirm " & _
                    CStr(shadowCleanupFailures) & " Shadow Unlocker cleanup/containment operation(s)."
    End If

    ' Download behavior is browser-side state and may survive wrapper/WebSocket teardown. Clear
    ' only when this wrapper attempted to change it; unrelated browser defaults remain untouched.
    ' Shutdown owns the result check so cleanup failure is not silently discarded immediately
    ' before ResetSessionBoundaryState forgets the pending/unknown flags.
    If m_downloadBehaviorCleanupRequired Then
        If Not ClearDownloadBehaviorBestEffort(False) Then
            If m_debugMode Then
                Debug.Print "BiDi CRITICAL: Shutdown could not confirm browser.setDownloadBehavior cleanup. " & _
                            "Reconnect before further download use; ConnectTo will perform the residual-state cleanup sweep."
            End If
        End If
    End If

    ' File-chooser interception is browser-side state and must be explicitly released BEFORE
    ' detaching or force-closing the transport. Keep a loud warning if confirmation fails.
    If m_fileChooserInterceptMayBeActive Then
        If Not ReleaseTrackedFileChooserInterceptionBestEffort(True) Then
            If m_debugMode Then
                Debug.Print "BiDi CRITICAL: Shutdown could not confirm native file chooser " & _
                            "interception cleanup. Reconnect before further chooser use."
            End If
        End If
    End If

    ' Discovery body collectors are browser/session-side state and can retain response data.
    ' Release them before subscription/transport teardown while a correlated command can still run.
    If m_bodyCollectorCleanupRequired Or Len(m_bodyCollectorId) > 0 Then
        Dim bodyShutdownCleanupFailure As String
        If Not ReleaseBodyDataCollectorBestEffort(bodyShutdownCleanupFailure) Then
            If m_debugMode Then Debug.Print "BiDi Warning: Shutdown could not confirm body collector cleanup. " & bodyShutdownCleanupFailure
        End If
    End If
    If m_requestBodyCollectorCleanupRequired Or Len(m_requestBodyCollectorId) > 0 Then
        Dim requestBodyShutdownCleanupFailure As String
        If Not ReleaseRequestBodyDataCollectorBestEffort(requestBodyShutdownCleanupFailure) Then
            If m_debugMode Then Debug.Print "BiDi Warning: Shutdown could not confirm request body collector cleanup. " & requestBodyShutdownCleanupFailure
        End If
    End If

    ' Subscription OWNERSHIP belongs to the BiDi session: IDs issued on an earlier connection
    ' can be unsubscribed from a later one. Event DELIVERY does not survive a reconnect
    ' (measured with msedgedriver), which is why ConnectTo binds m_boundConnectionGeneration.
    ' Use one bounded
    ' unsubscribe while the socket is still live. If acknowledgement is lost, retain only the
    ' issued IDs and session identity so a same-session ConnectTo must reconcile them first.
    If Not ReleaseTrackedSubscriptionsBeforeClearBestEffort(2000) Then
        CaptureTrackedSubscriptionsForDeferredCleanup
        If m_debugMode Then
            Debug.Print "BiDi Warning: Shutdown deferred subscription cleanup to the next same-session ConnectTo."
        End If
    End If
    
    ' ForceClose skips acknowledged CDP detach because teardown should not spend a receive
    ' timeout on a suspended browser. The tunnel dies with the BiDi socket. Graceful callers
    ' may use Shutdown ForceClose:=False.
    If ForceClose Then
        m_cdpSessionId = ""
    ElseIf m_cdpSessionId <> "" Then
        Dim params As New Dictionary
        params.Add "session", m_cdpSessionId
        ExecuteBiDiCommand "goog:cdp.detachSession", params, True
        m_cdpSessionId = ""
    End If
    
    ' Order matters: drop flags before releasing collections, otherwise a guarded append
    ' path can observe m_isRecording=True with m_recorderLogs already Nothing. Subscription
    ' ownership has already been released or copied into the deferred-ID registry above.
    ResetSessionBoundaryState
    ClearStateCore False

    If ForceClose Then
        socket_.ForceClose
    Else
        ' Graceful shutdown must explicitly end the transport even when another object
        ' still holds a reference to the communicator.
        socket_.Disconnect
    End If

    ' The communicator may reject teardown during command-correlation UI yield or while raising
    ' StateChanged. Do not mark shutdown complete while the transport can still block ConnectTo.
    Select Case socket_.state
        Case StateConnected, StateConnecting
            If m_debugMode Then
                Debug.Print "BiDi CRITICAL: Transport teardown was rejected by the communicator " & _
                            "(state=" & CStr(socket_.state) & "). Call Shutdown again after the " & _
                            "current command or StateChanged handler returns."
            End If
            Exit Sub
    End Select

    ' Retain the disconnected communicator so this wrapper remains reusable, as ConnectTo's
    ' own error message promises. ForceClose and Disconnect are both idempotent. Deferred
    ' subscription cleanup carries its own session identity, so the active identity can be dropped.
    m_currentSessionIdentity = vbNullString
    m_shutdownCompleted = True
    
    If m_debugMode Then Debug.Print "BiDi: Shutdown sequence completed."
End Sub

Private Sub UpdateWaitTelemetry(ByVal mode As waitMode, ByRef ctx As Dictionary)
    On Error Resume Next
    
    Dim msg As String, colorCode As String
    Dim targetCtx As String: targetCtx = ResolveTargetContext(CStr(ctx("contextId")))
    
    Select Case mode
        Case WaitMode_UrlContains
            msg = "BiDi: Waiting for URL..." & vbLf & "Pattern: " & ctx("partialUrl")
            colorCode = "#00FF00" ' Green
            
        Case WaitMode_SpaIdle
            Dim idleTime As Double
            If ctx.Exists("stableWindowStarted") Then
                If CBool(ctx("stableWindowStarted")) Then
                    idleTime = (socket_.nowMs() - CDbl(ctx("stableStart"))) / 1000
                Else
                    idleTime = 0#
                End If
            End If
            Dim targetIdle As Double: targetIdle = CLng(ctx("minStableMs")) / 1000

            ' HUD pending types may lag DOM/visibility by one poll because telemetry precedes probe
            ' evaluation; network latches during the preceding event drain.
            Dim sigPending As String: sigPending = BuildSignalPendingDesc()

            ' A network hit is latched before its stableStart reset is acknowledged on the next poll.
            ' Treat that gap as synchronizing to prevent a false green Stable flash.
            Dim netResetPending As Boolean
            netResetPending = m_sigNetArmed And m_sigNetSeen
            If netResetPending And ctx.Exists("sigNetAcked") Then netResetPending = Not CBool(ctx("sigNetAcked"))

            If idleTime < targetIdle Then
                colorCode = "#FF4444" ' Red (Busy: DOM/network still churning)
                msg = "BiDi: [SPA SYNC]" & vbLf & "Status: Synchronizing..."
            ElseIf Len(sigPending) > 0 Then
                ' DOM quiet with a closed signal gate is amber Awaiting signal, not Stable.
                colorCode = "#FFAA00" ' Amber (Gated: awaiting signal)
                msg = "BiDi: [SPA SYNC]" & vbLf & "Status: Awaiting signal (" & sigPending & ")"
            ElseIf netResetPending Then
                colorCode = "#FF4444" ' Red (post-hit reset imminent)
                msg = "BiDi: [SPA SYNC]" & vbLf & "Status: Synchronizing..."
            Else
                colorCode = "#00FF00" ' Green (Stable: gate open or ungated)
                msg = "BiDi: [SPA SYNC]" & vbLf & "Status: Stable"
            End If
    End Select
    
    ' Fingerprint unchanged HUD state to suppress redundant socket traffic.
    Dim currentHudKey As String: currentHudKey = msg & "|" & colorCode
    
    If targetCtx <> m_lastHudCtx Then
        m_lastHudKey = ""
        m_lastHudCtx = targetCtx
        m_lastHudRetryTick = 0
    End If
    
    If currentHudKey = m_lastHudKey Then Exit Sub
    
    If m_lastHudRetryTick > 0 Then
        If socket_.elapsedMs(m_lastHudRetryTick) < 500 Then Exit Sub
    End If
    
    Dim safeMsg As String: safeMsg = Replace(Replace(msg, "\", "\\"), "'", "\'")
    safeMsg = Replace(Replace(safeMsg, vbCr, ""), vbLf, "\n")
    Dim safeColor As String: safeColor = Replace(colorCode, "'", "\'")
    Dim js As String: js = ""
    js = js & "(function(){ var b=document.body; if(!b) return; var MSG='" & safeMsg & "', CLR='" & safeColor & "';"
    js = js & " var h=document.getElementById('vba-bidi-hud'); if(!h){ h=document.createElement('div'); h.id='vba-bidi-hud';"
    js = js & " h.style.cssText='position:fixed;top:15px;right:15px;z-index:2147483647;padding:10px;font-family:monospace;font-size:12px;background:rgba(0,0,0,0.85);color:#00FF00;border:1px solid #00FF00;border-radius:6px;pointer-events:none;box-shadow:0 4px 15px rgba(0,0,0,0.5);min-width:180px;white-space:pre-wrap;'; b.appendChild(h);}"
    js = js & " h.innerText=MSG; h.style.borderColor=CLR; h.style.color=CLR; return true;})()"
    
    Call Me.CallScript(js, Nothing, targetCtx, False, False, 1000, _
                       Silent:=True, allowAmbiguousRetry:=True)
    
    If Err.Number = 0 Then
        m_lastHudKey = currentHudKey
        m_lastHudRetryTick = 0
    Else
        m_lastHudRetryTick = socket_.NowTicks()
    End If
    
    On Error GoTo 0
End Sub

Private Function GetHudJs(ByVal snippetType As String) As String
    Dim js As String: js = ""
    Select Case LCase(snippetType)
        Case "init"
            js = js & "(function(){if(document.getElementById('vba-bidi-hud')) return;"
            js = js & "const h=document.createElement('div'); h.id='vba-bidi-hud';"
            js = js & "h.style.cssText='position:fixed;top:15px;right:15px;z-index:2147483647;padding:10px;font-family:monospace;font-size:12px;background:rgba(0,0,0,0.85);color:#00FF00;border:1px solid #00FF00;border-radius:6px;pointer-events:none;box-shadow:0 4px 15px rgba(0,0,0,0.5);min-width:180px;white-space:pre-wrap;';"
            js = js & "h.innerText='BiDi: Initializing...'; document.body.appendChild(h);})();"
            GetHudJs = js
                       
        Case "remove"
            GetHudJs = "(function(){const h=document.getElementById('vba-bidi-hud'); if(h)h.remove();})();"
    End Select
End Function

Private Function NextShadowUnlockerGuardGeneration() As Double
    ' QPC is system-wide and monotonic, so a later wrapper instance naturally supersedes any
    ' orphaned preload from an earlier instance even after local generation state was lost.
    Dim candidate As Double
    candidate = Fix(socket_.nowMs() * 1000#)

    If candidate <= m_lastShadowUnlockerGuardGeneration Then
        candidate = m_lastShadowUnlockerGuardGeneration + 1#
    End If

    m_lastShadowUnlockerGuardGeneration = candidate
    NextShadowUnlockerGuardGeneration = candidate
End Function

Private Function ShadowUnlockerGenerationLiteral(ByVal generation As Double) As String
    ShadowUnlockerGenerationLiteral = Format$(generation, "0")
End Function

Private Function BuildShadowUnlockerPreloadSource(ByVal generation As Double, _
                                                  ByVal enabled As Boolean) As String
    Dim enabledLiteral As String
    If enabled Then
        enabledLiteral = "true"
    Else
        enabledLiteral = "false"
    End If

    Dim js As String
    js = "function(){const rk=Symbol.for('seleniumvba.bidi.shadow_unlocker.v44')," & _
         "g=" & ShadowUnlockerGenerationLiteral(generation) & ",en=" & enabledLiteral & ";"
    js = js & "const prior=globalThis[rk];if(prior&&Number(prior.g)>=g)return;if(prior)prior.enabled=false;"
    js = js & "if(prior&&prior.wrapper&&prior.original&&Element.prototype.attachShadow===prior.wrapper){" & _
              "try{Element.prototype.attachShadow=prior.original}catch(_){ }}"
    js = js & "const s={g:g,enabled:en,original:null,wrapper:null};globalThis[rk]=s;if(!en)return;"
    js = js & "const original=Element.prototype.attachShadow;if(typeof original!=='function')return;s.original=original;"
    js = js & "const wrapper=function(options){const next=s.enabled?Object.assign({},options||{},{mode:'open'}):options;" & _
              "const r=Reflect.apply(original,this,[next]);" & _
              "if(s.enabled){try{const p=globalThis.__vbaIdleProbe;if(p&&typeof p.observeShadowRoot==='function')p.observeShadowRoot(r)}catch(_){ }" & _
              "try{const fh=globalThis[Symbol.for('seleniumvba.frame.dom.shadow')];if(typeof fh==='function')fh(r)}catch(_){ }}" & _
              "return r};s.wrapper=wrapper;Element.prototype.attachShadow=wrapper;}"

    BuildShadowUnlockerPreloadSource = js
End Function

Private Function BuildShadowUnlockerRuntimeCleanupSource() As String
    BuildShadowUnlockerRuntimeCleanupSource = _
        "function(){const rk=Symbol.for('seleniumvba.bidi.shadow_unlocker.v44'),s=globalThis[rk];" & _
        "if(!s)return false;s.enabled=false;if(s.wrapper&&s.original&&Element.prototype.attachShadow===s.wrapper){" & _
        "try{Element.prototype.attachShadow=s.original}catch(_){return false}}return true;}"
End Function

Private Function TryAddShadowUnlockerPreload(ByVal generation As Double, _
                                             ByVal enabled As Boolean, _
                                             ByRef scriptId As String, _
                                             ByRef failureNumber As Long, _
                                             ByRef failureSource As String, _
                                             ByRef failureDescription As String) As Boolean
    scriptId = vbNullString
    failureNumber = 0
    failureSource = vbNullString
    failureDescription = vbNullString

    On Error GoTo failed

    Dim params As New Dictionary
    params.Add "functionDeclaration", BuildShadowUnlockerPreloadSource(generation, enabled)

    Dim raw As String
    raw = ExecuteBiDiCommand("script.addPreloadScript", params, True, _
                             allowAmbiguousRetry:=False, _
                             allowContextRetarget:=False)

    Dim json As Object
    Set json = ValidateProtocolResponse(raw, "script.addPreloadScript")

    scriptId = RequirePathString( _
        json, "result.script", ERR_BIDI_PROTOCOL, _
        "BiDi:Protocol:script.addPreloadScript", _
        "Shadow Unlocker preload registration succeeded without returning result.script.")

    TryAddShadowUnlockerPreload = True
    Exit Function

failed:
    failureNumber = Err.Number
    failureSource = Err.source
    failureDescription = Err.description
    Err.Clear
End Function

Private Function TryInstallShadowUnlockerSuppressor(ByRef scriptId As String, _
                                                    ByRef failureNumber As Long, _
                                                    ByRef failureSource As String, _
                                                    ByRef failureDescription As String) As Boolean
    Dim previousSuppressorId As String
    previousSuppressorId = m_shadowUnlockerSuppressorScriptId

    Dim generation As Double
    generation = NextShadowUnlockerGuardGeneration()

    If Not TryAddShadowUnlockerPreload(generation, False, scriptId, _
                                       failureNumber, failureSource, failureDescription) Then
        m_shadowUnlockerContainmentRisk = True
        Exit Function
    End If

    m_shadowUnlockerSuppressorScriptId = scriptId
    m_shadowUnlockerContainmentRisk = False

    If Len(previousSuppressorId) > 0 And _
       StrComp(previousSuppressorId, scriptId, vbBinaryCompare) <> 0 Then
        Dim oldErrNum As Long
        Dim oldErrSource As String
        Dim oldErrDesc As String
        Call TryRemovePreloadScript(previousSuppressorId, False, oldErrNum, oldErrSource, oldErrDesc)
    End If

    If m_debugMode Then
        Debug.Print "BiDi: Shadow DOM Unlocker containment preload registered (ID: " & _
                    scriptId & ", generation=" & ShadowUnlockerGenerationLiteral(generation) & ")"
    End If

    TryInstallShadowUnlockerSuppressor = True
End Function

Private Sub BestEffortRemoveKnownShadowUnlockerSuppressor()
    If Len(m_shadowUnlockerSuppressorScriptId) = 0 Then Exit Sub

    Dim scriptId As String
    scriptId = m_shadowUnlockerSuppressorScriptId

    Dim errNum As Long
    Dim errSource As String
    Dim errDesc As String
    If TryRemovePreloadScript(scriptId, False, errNum, errSource, errDesc) Then
        m_shadowUnlockerSuppressorScriptId = vbNullString
    ElseIf m_debugMode Then
        Debug.Print "BiDi Warning: inert Shadow Unlocker containment preload could not be removed. " & _
                    "ID=" & scriptId & AppendErrorDescription(errDesc)
    End If
End Sub

' Addressed to the window realm when one is listed (see TryResolveWindowRealmForContext).
Private Function TryRestoreShadowUnlockerInContext(ByVal contextId As String, _
                                                   ByRef failureDescription As String) As Boolean
    failureDescription = vbNullString
    On Error GoTo failed

    Dim target As New Dictionary
    Dim realmId As String
    If TryResolveWindowRealmForContext(contextId, realmId) Then
        target.Add "realm", realmId
    Else
        target.Add "context", contextId
    End If

    Dim args As New Collection
    Dim params As New Dictionary
    params.Add "functionDeclaration", BuildShadowUnlockerRuntimeCleanupSource()
    params.Add "arguments", args
    params.Add "target", target
    params.Add "awaitPromise", False

    Dim raw As String
    raw = ExecuteBiDiCommand("script.callFunction", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)
    Call ValidateProtocolResponse(raw, "script.callFunction")

    TryRestoreShadowUnlockerInContext = True
    Exit Function

failed:
    failureDescription = "Err " & CStr(Err.Number) & ": " & Err.description
    Err.Clear
End Function

Private Function RestoreShadowUnlockerInCurrentRealmsBestEffort() As Long
    If socket_ Is Nothing Then Exit Function
    If socket_.state <> StateConnected Then Exit Function

    On Error GoTo TreeFailed

    Dim params As New Dictionary
    Dim raw As String
    raw = ExecuteBiDiCommand("browsingContext.getTree", params, True, _
                             allowAmbiguousRetry:=True, _
                             allowRecoveryRetry:=False, _
                             allowContextRetarget:=False, _
                             commandTimeoutMs:=2000)

    Dim tree As Object
    Set tree = ValidateProtocolResponse(raw, "browsingContext.getTree")

    Dim roots As Collection
    Set roots = GetPathObject(tree, "result.contexts")
    If roots Is Nothing Then Exit Function

    Dim contexts As New Collection
    CollectContextIdsForCleanup roots, contexts

    Dim i As Long
    Dim failure As String
    For i = 1 To contexts.Count
        If Not TryRestoreShadowUnlockerInContext(CStr(contexts(i)), failure) Then
            RestoreShadowUnlockerInCurrentRealmsBestEffort = _
                RestoreShadowUnlockerInCurrentRealmsBestEffort + 1
            If m_debugMode Then
                Debug.Print "BiDi Warning: Shadow Unlocker runtime restoration failed for context " & _
                            Left$(CStr(contexts(i)), 16) & "... | " & failure
            End If
        End If
    Next i
    Exit Function

TreeFailed:
    RestoreShadowUnlockerInCurrentRealmsBestEffort = 1
    If m_debugMode Then
        Debug.Print "BiDi Warning: Shadow Unlocker runtime restoration could not enumerate contexts. " & _
                    "Err " & CStr(Err.Number) & ": " & Err.description
    End If
    Err.Clear
End Function

' Removes the tracked preload when possible, restores attachShadow in every current browsing
' context, then leaves a higher-generation inert preload at the session boundary. This mirrors
' the AutoClicker containment rule and covers older registrations whose response ID was lost.
Private Function ReleaseGlobalShadowUnlockerBestEffort() As Long
    Dim hadShadowState As Boolean
    hadShadowState = m_shadowUnlockerRegistered Or _
                     Len(m_shadowUnlockerScriptId) > 0 Or _
                     Len(m_shadowUnlockerSuppressorScriptId) > 0 Or _
                     m_shadowUnlockerContainmentRisk
    If Not hadShadowState Then Exit Function

    Dim containmentRequired As Boolean
    containmentRequired = m_shadowUnlockerContainmentRisk

    If Len(m_shadowUnlockerScriptId) > 0 Then
        Dim removeErrNum As Long
        Dim removeErrSource As String
        Dim removeErrDesc As String
        If TryRemovePreloadScript(m_shadowUnlockerScriptId, False, _
                                  removeErrNum, removeErrSource, removeErrDesc) Then
            m_shadowUnlockerRegistered = False
            m_shadowUnlockerScriptId = vbNullString
        Else
            containmentRequired = True
            ReleaseGlobalShadowUnlockerBestEffort = ReleaseGlobalShadowUnlockerBestEffort + 1
            If m_debugMode Then
                Debug.Print "BiDi CRITICAL: Shadow Unlocker tracked preload removal was not confirmed. " & _
                            "ID=" & m_shadowUnlockerScriptId & AppendErrorDescription(removeErrDesc)
            End If
        End If
    End If

    Dim restoreFailures As Long
    restoreFailures = RestoreShadowUnlockerInCurrentRealmsBestEffort()
    ReleaseGlobalShadowUnlockerBestEffort = ReleaseGlobalShadowUnlockerBestEffort + restoreFailures

    ' Always leave one newer inert generation at the session boundary, even when the tracked
    ' active ID was removed successfully. This is deliberate hard-reset insurance for an older
    ' addPreloadScript response that may have been lost by a previous wrapper instance.
    Dim suppressorId As String
    Dim suppressErrNum As Long
    Dim suppressErrSource As String
    Dim suppressErrDesc As String
    If Not TryInstallShadowUnlockerSuppressor(suppressorId, suppressErrNum, _
                                              suppressErrSource, suppressErrDesc) Then
        ReleaseGlobalShadowUnlockerBestEffort = ReleaseGlobalShadowUnlockerBestEffort + 1
        If m_debugMode Then
            Debug.Print "BiDi CRITICAL: Shadow Unlocker session-boundary containment could not be confirmed." & _
                        AppendErrorDescription(suppressErrDesc)
        End If
    ElseIf containmentRequired And m_debugMode Then
        Debug.Print "BiDi: Shadow Unlocker ambiguous residual state contained for future realms."
    End If
End Function

' Returns the registered preload script ID. Raises on protocol or malformed-response failure.
Public Function ExecuteEnableGlobalShadowUnlocker() As String
    If m_shadowUnlockerRegistered And Len(m_shadowUnlockerScriptId) > 0 Then
        ExecuteEnableGlobalShadowUnlocker = m_shadowUnlockerScriptId
        If m_debugMode Then
            Debug.Print "BiDi: Global Shadow DOM Unlocker already registered (ID: " & _
                        m_shadowUnlockerScriptId & ")"
        End If
        Exit Function
    End If

    If m_shadowUnlockerRegistered Then
        m_shadowUnlockerRegistered = False
        m_shadowUnlockerScriptId = vbNullString
    End If

    ' A prior ambiguous add must first be covered by a newer inert generation. If containment
    ' cannot be established, do not stack another state-changing preload on top of uncertainty.
    If m_shadowUnlockerContainmentRisk Then
        Dim riskSuppressorId As String
        Dim riskErrNum As Long
        Dim riskErrSource As String
        Dim riskErrDesc As String
        If Not TryInstallShadowUnlockerSuppressor(riskSuppressorId, riskErrNum, _
                                                  riskErrSource, riskErrDesc) Then
            Dim riskRaiseNum As Long
            riskRaiseNum = riskErrNum
            If riskRaiseNum = 0 Then riskRaiseNum = ERR_BIDI_PROTOCOL
            Err.Raise riskRaiseNum, "BiDi:ExecuteEnableGlobalShadowUnlocker", _
                      "Shadow Unlocker registration blocked because a prior ambiguous preload " & _
                      "could not be contained." & AppendErrorDescription(riskErrDesc)
        End If
    End If

    Dim generation As Double
    generation = NextShadowUnlockerGuardGeneration()

    Dim scriptId As String
    Dim addErrNum As Long
    Dim addErrSource As String
    Dim addErrDesc As String
    If Not TryAddShadowUnlockerPreload(generation, True, scriptId, _
                                       addErrNum, addErrSource, addErrDesc) Then
        Dim finalDesc As String
        finalDesc = addErrDesc

        If IsAmbiguousDispatchFailure(addErrNum, addErrSource, addErrDesc) Then
            m_shadowUnlockerContainmentRisk = True

            Dim containmentId As String
            Dim containmentErrNum As Long
            Dim containmentErrSource As String
            Dim containmentErrDesc As String
            If TryInstallShadowUnlockerSuppressor(containmentId, containmentErrNum, _
                                                  containmentErrSource, containmentErrDesc) Then
                finalDesc = finalDesc & vbCrLf & _
                            "ShadowUnlockerAmbiguousContained: a higher-generation inert preload " & _
                            "was installed, so any untracked registration cannot alter attachShadow " & _
                            "in future realms."
            Else
                finalDesc = finalDesc & vbCrLf & _
                            "ShadowUnlockerAmbiguousUncontained: browser-side preload state may " & _
                            "remain active." & AppendErrorDescription(containmentErrDesc)
            End If
        End If

        Dim addRaiseNum As Long
        addRaiseNum = addErrNum
        If addRaiseNum = 0 Then addRaiseNum = ERR_BIDI_PROTOCOL

        Dim addRaiseSource As String
        addRaiseSource = addErrSource
        If Len(addRaiseSource) = 0 Then addRaiseSource = "BiDi:ExecuteEnableGlobalShadowUnlocker"

        Err.Raise addRaiseNum, addRaiseSource, finalDesc
    End If

    m_shadowUnlockerRegistered = True
    m_shadowUnlockerScriptId = scriptId
    m_shadowUnlockerContainmentRisk = False
    ExecuteEnableGlobalShadowUnlocker = scriptId

    ' A successful higher generation supersedes a previous containment preload in every future
    ' realm, so removing the known inert preload is only resource cleanup, not a correctness gate.
    BestEffortRemoveKnownShadowUnlockerSuppressor
    
    If m_debugMode Then
        Debug.Print "BiDi: Global Shadow DOM Unlocker registered (ID: " & scriptId & _
                    ", generation=" & ShadowUnlockerGenerationLiteral(generation) & ")"
    End If
End Function

Private Function TryEnableGlobalShadowUnlocker( _
    ByRef failureNumber As Long, _
    ByRef failureSource As String, _
    ByRef failureDescription As String) As Boolean
    failureNumber = 0
    failureSource = vbNullString
    failureDescription = vbNullString

    On Error GoTo failed
    Call ExecuteEnableGlobalShadowUnlocker
    TryEnableGlobalShadowUnlocker = True
    Exit Function

failed:
    failureNumber = Err.Number
    failureSource = Err.source
    failureDescription = Err.description
    Err.Clear
End Function

Private Function TryPreparePhase(ByVal ctx As String, _
                                  ByVal waitNet As Boolean, _
                                  ByVal isRetry As Boolean, _
                                  ByRef outErrNum As Long, _
                                  ByRef outErrDesc As String, _
                                  ByRef outErrSrc As String) As Long
    Dim capturedErr As Long
    
    If waitNet Then
        On Error Resume Next
        Call PrepareProbeForAction(ctx)
        capturedErr = Err.Number
        If capturedErr <> 0 Then
            outErrNum = capturedErr: outErrDesc = Err.description: outErrSrc = Err.source
            On Error GoTo 0
            TryPreparePhase = capturedErr: Exit Function
        End If
        On Error GoTo 0
    End If
    
    If isRetry Then
        On Error Resume Next
        If StrComp(ctx, m_mainContextId, vbBinaryCompare) = 0 Then
            Call UpdateMainContextId(True, True) ' forceRefresh:=True, Silent:=True
        Else
            If Not m_validatedContexts Is Nothing Then
                If m_validatedContexts.Exists(ctx) Then m_validatedContexts.Remove ctx
            End If
            Call ResolveTargetContext(ctx)
        End If
        capturedErr = Err.Number
        If capturedErr <> 0 Then
            outErrNum = capturedErr: outErrDesc = Err.description: outErrSrc = Err.source
            On Error GoTo 0
            TryPreparePhase = capturedErr: Exit Function
        End If
        On Error GoTo 0
    End If
    
    TryPreparePhase = 0
End Function

' True (default): when an XPath matches several elements, click/input/select use the
' first visible one. False restores strict document order.
Public Property Get PreferVisibleMatch() As Boolean
    PreferVisibleMatch = Not m_noVisibleMatchPreference
End Property
Public Property Let PreferVisibleMatch(ByVal Value As Boolean)
    m_noVisibleMatchPreference = Not Value
End Property

' False (default): ExecuteClick uses element.click(). True: hit-tests the target center and sends
' a native pointer click, falling back to element.click() when the target is not topmost.
' ExecuteRegisterAutoClicker and the focus click before native key input stay synthetic.
Public Property Get UseTrustedClick() As Boolean
    UseTrustedClick = m_useTrustedClick
End Property
Public Property Let UseTrustedClick(ByVal Value As Boolean)
    m_useTrustedClick = Value
End Property

' False (default): ExecuteInputValue uses the key-event path unless useNativeKeys:=True is passed.
' True: ExecuteInputValue calls that omit useNativeKeys use native key input (input.performActions).
' Precedence: an explicit useNativeKeys argument always wins (unchanged behavior); an explicit
' useKeyEvents:=False without useNativeKeys keeps the direct value write; otherwise this property.
' Native key input is unavailable on realm-routed tabs ([CONTEXT-ROUTE] route=realm) and raises.
Public Property Get UseNativeKeys() As Boolean
    UseNativeKeys = m_useNativeKeys
End Property
Public Property Let UseNativeKeys(ByVal Value As Boolean)
    m_useNativeKeys = Value
End Property

' The forensic incident ring is independent of Discovery Log recording and DebugMode.
' GetForensicIncidentLog returns a snapshot so callers cannot mutate the internal ring.
Public Property Get ForensicIncidentCount() As Long
    EnsureForensicIncidentLog
    ForensicIncidentCount = m_forensicIncidentLogs.Count
End Property

Public Property Get ForensicIncidentDroppedHeadCount() As Long
    ForensicIncidentDroppedHeadCount = m_forensicIncidentDroppedHeadCount
End Property

Public Function GetForensicIncidentLog() As Collection
    EnsureForensicIncidentLog

    Dim snapshot As New Collection
    Dim Item As Variant
    For Each Item In m_forensicIncidentLogs
        snapshot.Add CStr(Item)
    Next Item

    Set GetForensicIncidentLog = snapshot
End Function

Public Sub ClearForensicIncidentLog()
    RejectIfExclusiveCaptureActive "ClearForensicIncidentLog"
    Set m_forensicIncidentLogs = New Collection
    m_forensicIncidentDroppedHeadCount = 0
End Sub

' DebugMode controls wrapper trace only; it does not affect Discovery Log or communicator
' wire tracing.
Public Property Get DebugMode() As Boolean
    DebugMode = m_debugMode
End Property
Public Property Let DebugMode(ByVal Value As Boolean)
    m_debugMode = Value
End Property

' Controls guarded Office DoEvents inside communicator connection/command waits.
' Default False preserves the non-reentrant wait behavior unless the caller explicitly opts in.
Public Property Get AllowUiPump() As Boolean
    AllowUiPump = socket_.AllowUiPump
End Property
Public Property Let AllowUiPump(ByVal Value As Boolean)
    socket_.AllowUiPump = Value
End Property

Public Property Get ShadowUnlockerRegistered() As Boolean
    ShadowUnlockerRegistered = m_shadowUnlockerRegistered
End Property
Public Property Get ShadowUnlockerScriptId() As String
    ShadowUnlockerScriptId = m_shadowUnlockerScriptId
End Property
Public Property Get AutoClickerRegistrationCount() As Long
    EnsureAutoClickerRegistry
    AutoClickerRegistrationCount = m_autoClickerScriptIds.Count
End Property
Public Function GetAutoClickerScriptId(ByVal xpath As Variant, _
                                       Optional ByVal searchShadow As Boolean = False) As String
    EnsureAutoClickerRegistry
    Dim registrationKey As String
    registrationKey = BuildAutoClickerKey(xpath, searchShadow, "GetAutoClickerScriptId")
    If m_autoClickerScriptIds.Exists(registrationKey) Then
        GetAutoClickerScriptId = CStr(m_autoClickerScriptIds(registrationKey))
    End If
End Function
Public Property Get LastSyncAttempted() As Boolean
    LastSyncAttempted = m_lastSyncAttempted
End Property
Public Property Get LastSyncSucceeded() As Boolean
    LastSyncSucceeded = m_lastSyncSucceeded
End Property
Public Property Get LastSyncErrorNumber() As Long
    LastSyncErrorNumber = m_lastSyncErrorNumber
End Property
Public Property Get LastSyncErrorSource() As String
    LastSyncErrorSource = m_lastSyncErrorSource
End Property
Public Property Get LastSyncErrorDescription() As String
    LastSyncErrorDescription = m_lastSyncErrorDescription
End Property

Private Function TryExecutePhase(ByVal ctx As String, _
                                  ByVal key As String, _
                                  ByVal args As Collection, _
                                  ByVal await As Boolean, _
                                  ByVal timeout As Long, _
                                  ByRef outResult As String, _
                                  ByRef outErrNum As Long, _
                                  ByRef outErrDesc As String, _
                                  ByRef outErrSrc As String) As Long
    On Error Resume Next
    
    ' Trusted clicks are opt-in. Measured on Google Flights (v6.8, 3/3 runs): with trusted clicks
    ' the search page shows "Oops, something went wrong", and enabling them on only some clicks
    ' still breaks the "Cheapest" recalculation. Use them only for sites that reject synthetic clicks.
    If key = "click" And m_useTrustedClick Then
        outResult = PerformTrustedClick(ctx, args, timeout)
    Else
        outResult = CallScript(GetActionJs(key), args, ctx, await, , timeout, allowAmbiguousRetry:=Not IsUnsafeToRetryAfterAmbiguousOutcome(key))
    End If
    
    TryExecutePhase = Err.Number
    If Err.Number <> 0 Then
        outErrNum = Err.Number
        outErrDesc = Err.description
        outErrSrc = Err.source
    End If
    On Error GoTo 0
End Function

' Post-action synchronization is best-effort after action success, except
' ERR_CONSENSUS_HALT which must stop the caller.
Private Sub TrySyncPhase(ByVal ctx As String, _
                         ByVal waitNet As Boolean, _
                         ByVal stable As Long, _
                         ByVal timeout As Long, _
                         ByVal chkUrl As Boolean)
    Dim syncErrNum As Long
    Dim syncErrDesc As String
    Dim syncErrSrc As String

    If waitNet Then
        m_lastSyncAttempted = True

        On Error Resume Next
        Err.Clear
        Call SyncAfterAction(ctx, stable, timeout, chkUrl)
        syncErrNum = Err.Number
        syncErrDesc = Err.description
        syncErrSrc = Err.source
        On Error GoTo 0

        m_lastSyncSucceeded = (syncErrNum = 0)
        If syncErrNum <> 0 Then RecordSyncFailure syncErrNum, syncErrSrc, syncErrDesc
    End If
    
    ' Never absorb ERR_CONSENSUS_HALT or a lost session: the action completed, but the
    ' caller must not continue on a transport that can no longer confirm anything.
    If syncErrNum = ERR_CONSENSUS_HALT Or syncErrNum = ERR_SESSION_CONTINUITY_LOST Then
        Err.Raise syncErrNum, syncErrSrc, syncErrDesc
    End If
    
    ' Ordinary synchronization failure does not undo the completed interaction.
    If syncErrNum <> 0 And m_debugMode Then
        Debug.Print "[" & Format(Now, "hh:mm:ss") & "] BiDi Warning: Post-action Sync failed (Status: " & syncErrNum & "): " & syncErrDesc
    End If
End Sub

' PostScript is disposable send-only infrastructure; completion must not be inferred.
Public Sub PostScript(ByVal js As String, _
                      Optional ByVal args As Collection = Nothing, _
                      Optional ByVal contextId As String = "")
    
    Dim params As New Dictionary, targetDic As New Dictionary
    Dim resolvedCtx As String: resolvedCtx = ResolveTargetContext(contextId)
    
    If resolvedCtx = "" Then Exit Sub

    Dim finalJs As String: finalJs = WrapInSafetyShell(js, 1000)

    If IsRealmRoutedContext(resolvedCtx) Then
        targetDic.Add "realm", RequireRoutedRealmId(resolvedCtx, "PostScript")
    Else
        targetDic.Add "context", resolvedCtx
    End If
    params.Add "functionDeclaration", finalJs

    Dim safeArgs As Collection
    If args Is Nothing Then
        Set safeArgs = New Collection
    Else
        Set safeArgs = args
    End If
    params.Add "arguments", safeArgs

    params.Add "target", targetDic
    params.Add "awaitPromise", True

    ' PostScript id 2 belongs to the communicator's reserved band; normal IDs cannot collide
    ' and its response is consumed internally.
    Dim requestDic As New Dictionary
    requestDic.Add "id", POST_SCRIPT_ID
    requestDic.Add "method", "script.callFunction"
    requestDic.Add "params", params
    
    ' This path bypasses response correlation but does not pump Office messages.
    socket_.PostScript WebJsonConverter.ConvertToJson(requestDic)
End Sub

' Converts arbitrary text to an XPath 1.0 string literal. The returned value is an XPath
' expression such as 'text', "text", or concat(...), not the original unescaped text.
Public Function XPathLiteral(ByVal text As String) As String
    XPathLiteral = EscapeXPathString(text)
End Function

' Escape XPath literals with single quotes, double quotes, or concat() when both quote
' types occur.
Private Function EscapeXPathString(ByVal text As String) As String
    If InStr(text, "'") = 0 Then
        EscapeXPathString = "'" & text & "'"
    ElseIf InStr(text, """") = 0 Then
        EscapeXPathString = """" & text & """"
    Else
        Dim parts() As String: parts = Split(text, "'")
        Dim result As String: result = "concat("
        Dim i As Long
        For i = LBound(parts) To UBound(parts)
            If i > LBound(parts) Then result = result & ",""'"","
            result = result & "'" & parts(i) & "'"
        Next i
        result = result & ")"
        EscapeXPathString = result
    End If
End Function

Private Sub Assign(ByRef dest As Variant, ByRef src As Variant)
    If IsObject(src) Then Set dest = src Else dest = src
End Sub

' GetPathValue traverses dot paths through Dictionaries and Collections; path indexes are
' zero-based while VBA Collection indexes are one-based.
Private Function InternalTraverseFromObject(ByVal root As Object, ByVal Path As String) As Variant
    ' TypeOf, not TypeName: TypeName costs ~180 us per call on parsed JSON objects (measured).
    If root Is Nothing Or Path = "" Then Exit Function
    
    Dim keys() As String: keys = Split(Path, ".")
    Dim current As Object: Set current = root
    Dim i As Long, idx As Long
    
    For i = 0 To UBound(keys) - 1
        If TypeOf current Is Dictionary Then
            If Not current.Exists(keys(i)) Then Exit Function
            If IsObject(current(keys(i))) Then Set current = current(keys(i)) Else Exit Function
        ElseIf TypeOf current Is Collection And IsNumeric(keys(i)) Then
            idx = CLng(keys(i)) + 1
            If idx < 1 Or idx > current.Count Then Exit Function
            If IsObject(current(idx)) Then Set current = current(idx) Else Exit Function
        Else: Exit Function
        End If
        If current Is Nothing Then Exit Function
    Next i
    
    Dim lastKey As String: lastKey = keys(UBound(keys))
    If TypeOf current Is Dictionary Then
        If current.Exists(lastKey) Then
            If IsObject(current(lastKey)) Then Set InternalTraverseFromObject = current(lastKey) _
            Else InternalTraverseFromObject = current(lastKey)
        End If
    ElseIf TypeOf current Is Collection And IsNumeric(lastKey) Then
        idx = CLng(lastKey) + 1
        If idx >= 1 And idx <= current.Count Then
            If IsObject(current(idx)) Then Set InternalTraverseFromObject = current(idx) _
            Else InternalTraverseFromObject = current(idx)
        End If
    End If
End Function

Private Function GetPathValue(ByVal root As Object, ByVal Path As String) As Variant
    Assign GetPathValue, InternalTraverseFromObject(root, Path)
End Function

Private Function GetPathString(ByVal root As Object, ByVal Path As String) As String
    Dim v As Variant: Assign v, GetPathValue(root, Path)

    ' Missing paths return Empty; explicit JSON null is represented as VBA Null.
    ' Both mean "no string value" to callers. Never pass Null to CStr.
    If IsObject(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function

    GetPathString = CStr(v)
End Function

' See "JSON field access policy" above TryGetObjectField.
Private Function RequirePathString(ByVal root As Object, _
                                   ByVal Path As String, _
                                   ByVal errorNumber As Long, _
                                   ByVal errorSource As String, _
                                   ByVal errorDescription As String) As String
    Dim v As Variant: Assign v, GetPathValue(root, Path)
    Dim state As String

    If IsEmpty(v) Then
        state = "missing"
    ElseIf IsNull(v) Then
        state = "null"
    ElseIf IsObject(v) Then
        state = "object"
    ElseIf Len(CStr(v)) = 0 Then
        state = "empty"
    Else
        RequirePathString = CStr(v)
        Exit Function
    End If

    Err.Raise errorNumber, errorSource, _
              errorDescription & " (" & Path & ": " & state & ")"
End Function

Private Function GetPathObject(ByVal root As Object, ByVal Path As String) As Object
    ' Verify Object type explicitly before Set; do not hide type errors with OERN.
    Dim v As Variant: Assign v, GetPathValue(root, Path)
    If IsObject(v) Then Set GetPathObject = v
End Function

Private Function GetCleanResult(ByVal jsonRaw As String) As Variant
    ' Only ParseJson is tolerant of malformed input; path traversal and assignment errors
    ' indicate structural bugs and must propagate.
    If Len(jsonRaw) = 0 Then GetCleanResult = Empty: Exit Function
    
    Dim parsed As Object
    On Error Resume Next
    Set parsed = WebJsonConverter.ParseJson(jsonRaw)
    Dim parseErr As Long: parseErr = Err.Number
    On Error GoTo 0
    
    If parseErr <> 0 Or parsed Is Nothing Then GetCleanResult = Empty: Exit Function
    
    Dim v As Variant: Assign v, GetPathValue(parsed, "value")
    If IsObject(v) Then
        If v Is Nothing Then GetCleanResult = Empty Else Set GetCleanResult = v
    Else: GetCleanResult = v
    End If
End Function

' Options are always searched across document and Shadow DOM; searchShadow applies to the trigger.
Public Sub ExecuteWizSelectDropdown(ByVal triggerXPath As Variant, _
                                    ByVal optionText As String, _
                                    Optional ByVal searchTimeoutMs As Long = 10000, _
                                    Optional ByVal maxTimeoutMs As Long = DEFAULT_IDLE_TIMEOUT_MS, _
                                    Optional ByVal contextId As String = "", _
                                    Optional ByVal searchShadow As Boolean = False, _
                                    Optional ByVal requireUnlocker As Boolean = False)
    Call SelectElementLocatorKind(searchShadow, requireUnlocker, "ExecuteWizSelectDropdown", triggerXPath)
    Dim targetCtx As String: targetCtx = ResolveTargetContext(contextId)

    Call Me.ExecuteElementAction( _
        triggerXPath, ElementActionClick, searchTimeoutMs:=searchTimeoutMs, _
        waitNetworkIdle:=False, maxTimeoutMs:=maxTimeoutMs, contextId:=targetCtx, _
        searchShadow:=searchShadow, requireUnlocker:=requireUnlocker)

    Call ExecuteUniqueVisibleRoleOptionClick( _
        targetCtx, optionText, searchTimeoutMs, True, maxTimeoutMs, _
        "ExecuteWizSelectDropdown")
End Sub

Private Function JwChar(ByRef b() As Byte, ByVal n As Long, ByVal c As Long) As Long
    If c < 1 Or c > n Then
        JwChar = -1
    ElseIf b(2 * c - 1) <> 0 Then
        JwChar = 256
    Else
        JwChar = b(2 * c - 2)
    End If
End Function

Private Function JwSkipWs(ByRef b() As Byte, ByVal n As Long, ByVal c As Long) As Long
    Do While c <= n
        If b(2 * c - 1) <> 0 Then Exit Do
        Select Case b(2 * c - 2)
            Case 32, 9, 10, 13
                c = c + 1
            Case Else
                Exit Do
        End Select
    Loop
    JwSkipWs = c
End Function


Private Function JwSkipString(ByRef raw As String, ByRef b() As Byte, ByVal n As Long, _
                              ByVal c As Long, ByRef escaped As Boolean) As Long
    Dim Q As Long, k As Long, bs As Long
    Q = c
    Do
        Q = InStr(Q + 1, raw, """", vbBinaryCompare)
        If Q = 0 Then
            JwSkipString = -1
            Exit Function
        End If
        bs = 0
        k = Q - 1
        Do While k > c
            If b(2 * k - 2) <> 92 Or b(2 * k - 1) <> 0 Then Exit Do
            bs = bs + 1
            k = k - 1
        Loop
        If (bs Mod 2) = 0 Then Exit Do
    Loop
    escaped = (InStr(1, Mid$(raw, c + 1, Q - c - 1), "\", vbBinaryCompare) > 0)
    JwSkipString = Q + 1
End Function

Private Function JwSkipValue(ByRef raw As String, ByRef b() As Byte, ByVal n As Long, ByVal c As Long) As Long
    Dim ch As Long, depth As Long, esc As Boolean
    ch = JwChar(b, n, c)
    If ch < 0 Then
        JwSkipValue = -1
        Exit Function
    End If
    If ch = 34 Then
        JwSkipValue = JwSkipString(raw, b, n, c, esc)
        Exit Function
    End If
    If ch = 123 Or ch = 91 Then
        Do While c <= n
            If b(2 * c - 1) <> 0 Then ch = 256 Else ch = b(2 * c - 2)
            Select Case ch
                Case 34
                    c = JwSkipString(raw, b, n, c, esc)
                    If c < 0 Then
                        JwSkipValue = -1
                        Exit Function
                    End If
                Case 123, 91
                    depth = depth + 1
                    c = c + 1
                Case 125, 93
                    depth = depth - 1
                    c = c + 1
                    If depth = 0 Then
                        JwSkipValue = c
                        Exit Function
                    End If
                Case Else
                    c = c + 1
            End Select
        Loop
        JwSkipValue = -1
        Exit Function
    End If
    Do While c <= n
        If b(2 * c - 1) <> 0 Then ch = 256 Else ch = b(2 * c - 2)
        Select Case ch
            Case 44, 125, 93, 32, 9, 10, 13
                Exit Do
        End Select
        c = c + 1
    Loop
    JwSkipValue = c
End Function


Private Function JwFindMember(ByRef raw As String, ByRef b() As Byte, ByVal n As Long, _
                              ByVal objPos As Long, ByVal key As String) As Long
    Dim c As Long, ke As Long, ks As Long, esc As Boolean
    JwFindMember = -1
    If JwChar(b, n, objPos) <> 123 Then Exit Function
    c = JwSkipWs(b, n, objPos + 1)
    Do While c <= n
        If JwChar(b, n, c) <> 34 Then Exit Function
        ks = c
        ke = JwSkipString(raw, b, n, c, esc)
        If ke < 0 Then Exit Function
        c = JwSkipWs(b, n, ke)
        If JwChar(b, n, c) <> 58 Then Exit Function
        c = JwSkipWs(b, n, c + 1)
        If Not esc Then
            If StrComp(Mid$(raw, ks + 1, ke - ks - 2), key, vbBinaryCompare) = 0 Then
                JwFindMember = c
                Exit Function
            End If
        End If
        c = JwSkipValue(raw, b, n, c)
        If c < 0 Then Exit Function
        c = JwSkipWs(b, n, c)
        If JwChar(b, n, c) <> 44 Then Exit Function
        c = JwSkipWs(b, n, c + 1)
    Loop
End Function


Private Function JwReadString(ByRef raw As String, ByRef b() As Byte, ByVal n As Long, _
                              ByVal c As Long, ByRef Value As String) As Boolean
    Dim e As Long, esc As Boolean
    Value = vbNullString
    If JwChar(b, n, c) <> 34 Then Exit Function
    e = JwSkipString(raw, b, n, c, esc)
    If e < 0 Or esc Then Exit Function
    Value = Mid$(raw, c + 1, e - c - 2)
    JwReadString = True
End Function


Private Function JwIsNull(ByRef raw As String, ByRef b() As Byte, ByVal n As Long, ByVal c As Long) As Boolean
    If JwChar(b, n, c) <> 110 Then Exit Function
    If Mid$(raw, c, 4) <> "null" Then Exit Function
    Select Case JwChar(b, n, c + 4)
        Case 44, 125, 93, 32, 9, 10, 13, -1
            JwIsNull = True
    End Select
End Function


Private Function JwReadLong(ByRef raw As String, ByRef b() As Byte, ByVal n As Long, _
                            ByVal c As Long, ByRef Value As Long) As Boolean
    Dim e As Long, k As Long, ch As Long
    Value = 0
    If c < 1 Then Exit Function
    e = JwSkipValue(raw, b, n, c)
    If e <= c Or e - c > 9 Then Exit Function
    For k = c To e - 1
        ch = JwChar(b, n, k)
        If ch < 48 Or ch > 57 Then Exit Function
    Next k
    Value = CLng(Mid$(raw, c, e - c))
    JwReadLong = True
End Function


' Cheap gate before field extraction. A false negative only falls back to the full parse, and
' every candidate is re-checked with IsRecorderSuppressedUrl / IsNoiseMime, so the token list
' affects speed, never what is suppressed. Keep it in step with IsNoiseUrl and IsNoiseMime.
' User idle-ignore patterns are deliberately not gated here (they still suppress after a parse).
Private Function RawMayHoldSuppressedUrl(ByRef raw As String) As Boolean
    If m_excludeScripts Then
        If InStr(1, raw, ".js", vbBinaryCompare) > 0 Or InStr(1, raw, ".mjs", vbBinaryCompare) > 0 Then
            RawMayHoldSuppressedUrl = True
            Exit Function
        End If
    End If
    If Not m_excludeResources Then Exit Function

    Dim token As Variant
    For Each token In Array(".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg", ".css", ".woff", ".ico", _
                            "data:", "/_next/static/", "webworker.js", _
                            "google-analytics", "googletagmanager", "doubleclick", "pagead", _
                            "/collect", "/pixel", "/beacon", _
                            """image/", """font/", "text/css")
        If InStr(1, raw, CStr(token), vbBinaryCompare) > 0 Then
            RawMayHoldSuppressedUrl = True
            Exit Function
        End If
    Next token
End Function

Private Function TryExtractRecorderScriptFastFields(ByRef raw As String, ByRef method As String, _
                                                    ByRef reqId As String, ByRef Url As String, _
                                                    ByRef redirectCount As Long) As Boolean
    On Error GoTo Fallback
    method = vbNullString: reqId = vbNullString: Url = vbNullString: redirectCount = 0
    If Not m_isRecording Then Exit Function
    If Not m_excludeScripts And Not m_excludeResources Then Exit Function
    If Not RawMayHoldSuppressedUrl(raw) Then Exit Function

    Dim b() As Byte: b = raw
    Dim n As Long: n = Len(raw)
    Dim root As Long: root = JwSkipWs(b, n, 1)
    If JwChar(b, n, root) <> 123 Then Exit Function

    Dim p As Long
    p = JwFindMember(raw, b, n, root, "method")
    If Not JwReadString(raw, b, n, p, method) Then Exit Function
    Select Case method
        Case "network.beforeRequestSent"
            If m_requestBodyCaptureActive Then Exit Function
        Case "network.responseCompleted"
        Case "network.fetchError"
            If m_debugMode Then Exit Function
        Case Else
            Exit Function
    End Select

    Dim params As Long: params = JwFindMember(raw, b, n, root, "params")
    If JwChar(b, n, params) <> 123 Then Exit Function
    p = JwFindMember(raw, b, n, params, "navigation")
    If Not JwIsNull(raw, b, n, p) Then Exit Function
    p = JwFindMember(raw, b, n, params, "redirectCount")
    If Not JwReadLong(raw, b, n, p, redirectCount) Then Exit Function

    Dim reqObj As Long: reqObj = JwFindMember(raw, b, n, params, "request")
    If JwChar(b, n, reqObj) <> 123 Then Exit Function
    p = JwFindMember(raw, b, n, reqObj, "request")
    If Not JwReadString(raw, b, n, p, reqId) Then Exit Function
    If Len(reqId) = 0 Then Exit Function

    If method = "network.responseCompleted" Then
        Dim resObj As Long: resObj = JwFindMember(raw, b, n, params, "response")
        If JwChar(b, n, resObj) <> 123 Then Exit Function
        p = JwFindMember(raw, b, n, resObj, "url")
        If Not JwReadString(raw, b, n, p, Url) Then Exit Function
        Dim mime As String
        p = JwFindMember(raw, b, n, resObj, "mimeType")
        If Not JwReadString(raw, b, n, p, mime) Then Exit Function
        If InStr(1, LCase$(mime), "json", vbBinaryCompare) > 0 Then Exit Function
        If m_sigNetArmed And Not m_sigNetSeen Then
            If UrlMatchesPattern(Url, m_sigNetPattern) Then Exit Function
        End If
    Else
        p = JwFindMember(raw, b, n, reqObj, "url")
        If Not JwReadString(raw, b, n, p, Url) Then Exit Function
        If StrComp(Url, "UNKNOWN", vbTextCompare) = 0 Then Exit Function
    End If
    If Len(Url) = 0 Then Exit Function
    ' Same suppression rule as FormatAndStoreLog; anything else takes the full parse.
    If Not IsRecorderSuppressedUrl(Url) Then
        If method <> "network.responseCompleted" Then Exit Function
        If Not m_excludeResources Then Exit Function
        If Not IsNoiseMime(mime) Then Exit Function
    End If

    TryExtractRecorderScriptFastFields = True
    Exit Function
Fallback:
    TryExtractRecorderScriptFastFields = False
End Function

Private Sub ApplyRecorderScriptFastPath(ByVal method As String, ByVal reqId As String, _
                                        ByVal Url As String, ByVal redirectCount As Long)
    If method = "network.beforeRequestSent" Then
        TrackRecorderRequestHopStartCore reqId, redirectCount
        CacheRecorderRequest reqId, Url
    Else
        TrackRecorderRequestHopTerminalCore reqId, redirectCount
    End If
    BumpSuppressed NormalizeEndpointKey(Url), IIf(IsIdleIgnored(Url), "skip", "track")
End Sub


Private Function ReadRawRequestHeaderState(ByRef raw As String, ByVal headerName As String, _
                                           ByRef Value As String) As Long
    On Error GoTo Uncertain
    ReadRawRequestHeaderState = RAW_HEADER_UNCERTAIN
    Value = vbNullString
    Dim b() As Byte: b = raw
    Dim n As Long: n = Len(raw)
    Dim root As Long: root = JwSkipWs(b, n, 1)
    Dim params As Long: params = JwFindMember(raw, b, n, root, "params")
    Dim reqObj As Long: reqObj = JwFindMember(raw, b, n, params, "request")
    Dim arr As Long: arr = JwFindMember(raw, b, n, reqObj, "headers")
    If JwChar(b, n, arr) <> 91 Then Exit Function

    Dim c As Long, e As Long, p As Long, nm As String, valObj As Long
    c = JwSkipWs(b, n, arr + 1)
    If JwChar(b, n, c) = 93 Then
        ReadRawRequestHeaderState = RAW_HEADER_ABSENT
        Exit Function
    End If
    Do While c <= n
        If JwChar(b, n, c) <> 123 Then Exit Function
        p = JwFindMember(raw, b, n, c, "name")
        If Not JwReadString(raw, b, n, p, nm) Then Exit Function
        If StrComp(nm, headerName, vbTextCompare) = 0 Then
            valObj = JwFindMember(raw, b, n, c, "value")
            p = JwFindMember(raw, b, n, valObj, "value")
            If JwReadString(raw, b, n, p, Value) Then
                ReadRawRequestHeaderState = RAW_HEADER_FOUND
            Else
                Value = vbNullString
            End If
            Exit Function
        End If
        e = JwSkipValue(raw, b, n, c)
        If e < 0 Then Exit Function
        c = JwSkipWs(b, n, e)
        Select Case JwChar(b, n, c)
            Case 44
                c = JwSkipWs(b, n, c + 1)
            Case 93
                ReadRawRequestHeaderState = RAW_HEADER_ABSENT
                Exit Function
            Case Else
                Exit Function
        End Select
    Loop
    Exit Function
Uncertain:
    ReadRawRequestHeaderState = RAW_HEADER_UNCERTAIN
    Value = vbNullString
End Function

Private Function TryReadRawRequestHeader(ByRef raw As String, ByVal headerName As String, _
                                         ByRef Value As String) As Boolean
    TryReadRawRequestHeader = (ReadRawRequestHeaderState(raw, headerName, Value) = RAW_HEADER_FOUND)
End Function


' Parser input reduction for recorded network events. The original raw event remains
' available for dispatch/body-scope decisions; only the JSON parser input is reduced.
Private Function TryBuildReducedRecorderEvent(ByRef raw As String, ByRef reduced As String) As Boolean
    On Error GoTo fail
    reduced = vbNullString
    If Not m_isRecording Then Exit Function
    If InStr(1, raw, """network.", vbBinaryCompare) = 0 Then Exit Function

    Dim b() As Byte: b = raw
    Dim n As Long: n = Len(raw)
    Dim root As Long: root = JwSkipWs(b, n, 1)
    Dim method As String
    If Not JwReadString(raw, b, n, JwFindMember(raw, b, n, root, "method"), method) Then GoTo Done
    Select Case method
        Case "network.beforeRequestSent", "network.responseCompleted", "network.fetchError"
        Case Else
            GoTo Done
    End Select

    Dim params As Long: params = JwFindMember(raw, b, n, root, "params")
    Dim reqObj As Long: reqObj = JwFindMember(raw, b, n, params, "request")
    If JwChar(b, n, reqObj) <> 123 Then GoTo Done

    ' Spans are [open bracket position, position after close bracket).
    Dim s1 As Long, e1 As Long, s2 As Long, e2 As Long, s3 As Long, e3 As Long
    Dim keepHeaders As Boolean
    keepHeaders = m_requestBodyCaptureActive
    If Not keepHeaders Then
        Dim sfs As String
        keepHeaders = (ReadRawRequestHeaderState(raw, "sec-fetch-site", sfs) = RAW_HEADER_UNCERTAIN)
    End If

    If Not keepHeaders Then
        JwArrayBounds raw, b, n, JwFindMember(raw, b, n, reqObj, "headers"), s1, e1
    End If
    JwArrayBounds raw, b, n, JwFindMember(raw, b, n, reqObj, "cookies"), s2, e2
    If method = "network.responseCompleted" Then
        JwArrayBounds raw, b, n, _
                      JwFindMember(raw, b, n, JwFindMember(raw, b, n, params, "response"), "headers"), _
                      s3, e3
    End If
    If s1 = 0 And s2 = 0 And s3 = 0 Then Exit Function

    ' Rebuild once in ascending order; the spans must not overlap.
    Dim cuts(1 To 3, 1 To 2) As Long
    Dim k As Long, m As Long, tmp As Long, cnt As Long
    If s1 > 0 Then cnt = cnt + 1: cuts(cnt, 1) = s1: cuts(cnt, 2) = e1
    If s2 > 0 Then cnt = cnt + 1: cuts(cnt, 1) = s2: cuts(cnt, 2) = e2
    If s3 > 0 Then cnt = cnt + 1: cuts(cnt, 1) = s3: cuts(cnt, 2) = e3

    For k = 1 To cnt - 1
        For m = k + 1 To cnt
            If cuts(m, 1) < cuts(k, 1) Then
                tmp = cuts(k, 1): cuts(k, 1) = cuts(m, 1): cuts(m, 1) = tmp
                tmp = cuts(k, 2): cuts(k, 2) = cuts(m, 2): cuts(m, 2) = tmp
            End If
        Next m
    Next k

    Dim pos As Long: pos = 1
    For k = 1 To cnt
        If cuts(k, 1) < pos Then GoTo fail
        reduced = reduced & Mid$(raw, pos, cuts(k, 1) - pos) & "[]"
        pos = cuts(k, 2)
    Next k
    reduced = reduced & Mid$(raw, pos)

    TryBuildReducedRecorderEvent = True
    Exit Function
Done:
    Exit Function
fail:
    reduced = vbNullString
    TryBuildReducedRecorderEvent = False
End Function

Private Sub JwArrayBounds(ByRef raw As String, ByRef b() As Byte, ByVal n As Long, ByVal pos As Long, _
                          ByRef s As Long, ByRef e As Long)
    s = 0: e = 0
    If JwChar(b, n, pos) <> 91 Then Exit Sub

    Dim endPos As Long
    endPos = JwSkipValue(raw, b, n, pos)
    If endPos <= pos + 2 Then Exit Sub

    s = pos
    e = endPos
End Sub

Private Function TryParseReducedJson(ByRef reduced As String, ByRef parsed As Object) As Boolean
    Dim candidate As Object
    Set parsed = Nothing

    On Error Resume Next
    Set candidate = socket_.ParseJsonText(reduced)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0

    If candidate Is Nothing Then Exit Function
    Set parsed = candidate
    TryParseReducedJson = True
End Function
