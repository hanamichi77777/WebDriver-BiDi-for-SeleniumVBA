# WebDriver BiDi for SeleniumVBA — Discovery Log Format

This document is the full reference for the manual Discovery Log (`StopAndSaveDiscoveryLog`).
The log file itself carries a compact marker glossary inline; this file holds the complete
definitions and the analysis methodology. Hand this file to an AI together with a log when
you need a precise, author-intended analysis.

## Markers (full LEGEND)

- [RES] carries: id=<reqId; a redirect chain reuses the SAME id, pairing its hops> key=<normalized network endpoint; URL fragment removed ([NAV] shows #<fragment-redacted>); query parameter names preserved with values stripped, except the rpcids value and token-shaped action values (operation names such as UpdateItem) retained> idle=<skip|track: was this URL in the idle probes ignore set>
- [REQ]=request start (network.beforeRequestSent; recording-only, not wired to consensus). During Discovery recording, GLOBAL network.responseCompleted remains subscribed through navigation URL-stability so [RES] and BODY candidate coverage are continuous. Per-request latency (dur=) is not computed.
- downloadEvents=on means both BiDi download events were subscribed; unavailable means the recorder cannot determine whether downloads occurred. [DOWNLOAD-WILL-BEGIN] and [DOWNLOAD-END] correlate by download/navigation IDs (download may be (missing); then match by context+navigation); [DOWNLOAD-END] status=complete is browser-reported, not a disk verification. URL keys are normalized; filepath is a basename only. Filenames and paths can still disclose sensitive details; review before sharing.
- A [RES] 200 followed by [ERR] net::ERR_ABORTED for a file may reflect handoff to native download handling; this pair ALONE proves neither successful nor failed download. Check [DOWNLOAD-END] when downloadEvents=on.
- [NAV-TARGET] = the URL passed to ExecuteNavigateAndGetStatus while recording, logged as given (query and fragment included). Review before sharing.
- [USER-PROMPT-OPENED]/[USER-PROMPT-CLOSED] = a JavaScript alert/confirm/prompt/beforeunload dialog. handler= is the session's unhandledPromptBehavior for that dialog: ignore = the dialog stayed open until a person (or an armed answer) closed it, and accepted= on CLOSED is that choice; accept/dismiss = the browser closed it at once, so accepted= reflects the session setting, not a human choice. messageLen/defaultValueLen/userTextLen are character counts only: dialog text and typed prompt text are never logged. ctx= follows the network-line rule.
- Manual [SPA-ACT] DOM sampling pauses while any dialog is open; promptPollPauses (in [RECORDER-QUEUE-STATS], shown when nonzero) counts those pauses. [USER-PROMPT-ARM]/[USER-PROMPT-DISARM] appear when automation armed an answer with ArmUserPromptAnswer; DISARM unused=true means no dialog consumed it; otherContextPrompts= counts dialogs it skipped because they opened in another tab.
- [USER-ACTION] records opt-in manual pointerdown/click/focusin/change event snapshots with target/actionable/ancestor/child/shadowHost clues. These are not verified XPaths; closed Shadow Roots may be opaque and ctx may change after navigation.
- Typed input contents are NEVER collected by this observer: valueLen= carries character counts only. For INPUT types button/submit/reset/image, the displayed value attribute may be recorded (max 96 chars); other INPUT values are shown as (len=N). On select change, selectedText= can include page-defined option labels, which may contain personal information. Unknown attribute values are omitted; only data-testid, data-test, data-qa, data-cy, and date-shaped data-iso expose data-* values (capped); other data-* attributes retain names only. class= keeps up to 96 chars of whole class names (a trailing ... means more names follow) on target, actionable, dialog, shadowHost and ancestors; a bare class means the value was left out (child elements, or no room in the line). URL attributes/frameUrl are resolved against the page base URL (where applicable), sanitized to origin+pathname, and capped; query and fragment are omitted. These are NOT literal DOM attributes.
- SELECT: selectedText on event=pointerdown is the choice BEFORE the list opens; on event=change or event=click it is the choice after picking. Re-picking the current value fires no change event, so an event=click line with selectedText and no change means the value stayed as shown (re-picked, or the list was closed without a new choice).
- When document.open/write replaces a document (for example an iframe filled by its parent page), the observer restores its own listeners inside the page. rehooks= in [USER-ACTION-STATS] counts only the rehooks requested by the wrapper, not these.
- frameUrl is read from page document location and may switch to a writer URL after document.open(). ctxUrl is the first observed NAV/DCL URL for the active READY realm, retained through same-realm rewrites (not a fresh getTree URL). READY uses ctxUrl=(pending) until its realm's first observed DCL. Resolve frames by ctx and verify live browsingContext.getTree before replay; never use frameUrl alone. Child option[selected] is an HTML default attribute; current SELECT choice comes from selectedText/selectedCount.
- Permitted locator attribute values and visible labels/text may still reveal personal information, and paths may carry identifiers. Review the entire log before sharing. [NAV-TARGET] is a separate existing field that may retain query/fragment values.
- [USER-ACTION-CONFIRM] pairs click to pointerdown within 1500ms by realm/seq; no confirm is not proof of failure. A click immediately after select change on the same element is suppressed as a duplicate, as are the click and focusin that a clicked <label> forwards to its control (the label click is the action; the control's change still follows). [USER-ACTION-STATS] records count, installs, missing realms, parse errors, listener rehooks/errors, and cleanup warnings. A rehook is requested only after repeated domContentLoaded with no new READY realm; it is not proof of document.open.
- A pointerdown with no [USER-ACTION-CONFIRM] can be a drag: HTML5 drag-and-drop, a slider, a scrollbar, or a text selection. Drops, scrolling, hover, and individual key presses (Enter, Tab, Esc, arrows) are not recorded, and neither are edits inside contenteditable editors (for example rich-text editors in an iframe). Do not replay such a pointerdown as a click without checking the live page.
- replayDropped (in [USER-ACTION-STATS]) counts action pushes the browser delivered again for the same realm and seq; each is logged only once. On Edge this happened when Back restored a page from the back/forward cache: no [NAV] appears, and [USER-ACTION-RESTORED] marks the page shown again. Replay that step with history navigation (ExecuteTraverseHistory), not a fresh navigate.
- Sequence checks: each realm's observer numbers its pointerdown/click/focusin/change pushes 1,2,3... (click-confirm reuses the pointerdown seq). [USER-ACTION-GAP] lists numbers below the highest logged seq that never arrived; reason=scope-dropped means the recorder itself discarded them while deciding popup scope (pendingOverflow/unresolvedDropped), reason=unaccounted means no recorder-side reason is known.
- Sequence checks (end): At Stop each live in-scope realm reports its last issued seq; [USER-ACTION-SEQ-END] status=gap lists numbers after the highest logged seq that never arrived. seqEndChecked counts realms verified this way; seqEndUnverified counts realms that could not be read (navigated away, closed, or dispose failed): their tail loss is unknown, not zero. [USER-ACTION-CONFIRM-ORPHAN] is a click confirm whose pointerdown never arrived. A gap shows that an action push was lost; it does not show the cause (compare asyncLossSinceStart fifoOverflow, but do not attribute an individual gap to it).
- event=focusin means an element gained focus, not necessarily an explicit user action. It may occur when focus returns to the opener after a popup closes, when a JS dialog closes, or after a keyboard Tab move. It also fires on the element that last had focus whenever the browser window or tab regains focus, including after Back shows a cached page ([USER-ACTION-RESTORED]); such a focusin is not a user action. Do not replay focusin alone as a click or keystroke; interpret it using surrounding actions and context transitions.
- actionable=(none) means no button, link, form control, label with a control, or ARIA widget role was on the event path (page background, a text-selection drag, or a custom clickable element without a role). Such lines carry no text=/children=; targetText= appears only when the target is not html/body, has at most 3 child elements, and its whole visible text is 60 chars or less (a short label, never a container dump). Do NOT turn an actionable=(none) line into a replay step without confirming it against the live DOM.
- sibling=k/n gives the position of the actionable element (or the target when actionable=(none)) among its parent's child elements with the same tag, as in XPath parent/button[k]. It appears only for elements without an id that have same-tag siblings, and it is the position at event time, not a stable locator; prefer text or attributes when they are distinctive. In text=/targetText=, \u00a0 marks a non-breaking space (U+00A0) that the page text really contains. XPath normalize-space() does not treat it as a space: build such text in VBA with ChrW(160), or match the words around it with contains().
- popupActions=True: the action observer is registered for ALL browsing contexts, but a [USER-ACTION] is logged only from the recorder top context, its descendant frames, and top-level contexts whose BiDi originalOpener (or parent frame) is already in scope. [USER-ACTION-SCOPE] status=added marks such a popup/tab with its opener ctx and first URL; use it to switch browsing context during replay (the popup is a separate top-level context, not a frame). Pushes from unrelated tabs and the STOP tab are discarded without logging their content; counts appear in [USER-ACTION-SCOPE-STATS].
- [USER-ACTION-SCOPE] status=ensured means the observer was re-attached or installed shortly (about 100-300 ms) after that popup's domContentLoaded (needed for window.open('') + document.write popups, and for same-origin window.open(url) popups whose initial about:blank realm is reused: their only READY shows frameUrl=[non-http-url]); actions made before it may be missing; ensure-failed means it could not be attached.
- [CONTEXT-ROUTE] route=realm means a tab opened by the page (BiDi originalOpener set) gave no reply to context-targeted commands while its window realm answered (seen on Edge). Element lookup and script calls for that tab then go to its window realm; UseTrustedClick=True, native keys and file selection are unavailable there and raise an error. route=context with reason=slow-but-not-realm-only means the tab was only slow and keeps the normal route. The verdict is renewed after each navigation of that tab.
- scopeDeferred=true marks an action held until its context's scope was resolved; its [t] and at= are the original receipt times, so it may physically appear after later lines (order by [t]). [SPA-ACT] DOM sampling still covers only the recorder top context's own document (not its iframes, not popups); network lines from popups carry ctx=other:.
- [SPA-ACT] is polled from the recorder top document only. DOM changes inside iframes (same-origin included) never appear in [SPA-ACT]; an iframe action followed by no [SPA-ACT] is NOT evidence that the frame did not change.
- [SPA-ACT-FRAME] (frameDomActivity=True) = a DOM mutation burst inside an in-scope iframe document, pushed by that frame's user-action observer (event-based, not polled) and NOT used for idle consensus or render evidence. Coalesced per about 300 ms; at most 50 distinct entries per line (dropped=n beyond); at most 600 lines per frame document. XPaths are relative to that frame's own document (switch to its ctx before using them); inside a Shadow Root they are relative to that root, as in [SPA-ACT]; a change to the root's own children is shown as DOM:<host path>::shadow-root. Shadow Roots are followed when found on inserted elements and, while the Shadow DOM Unlocker is enabled, as soon as attachShadow creates them. Pushes from a frame whose scope was not yet resolved are discarded and counted in [FRAME-DOM-STATS] unscopedDropped.
- [DISCOVERY-CONTROL] marks a separate, opt-in control tab. [DISCOVERY-STOP] source=control-tab means STOP clicked; source=control-tab-closed means the tab was closed; source=time-limit means the safety maximum elapsed. Control-tab cleanup is separate; the target page DOM is unchanged.
- [RECORDER-QUEUE-STATS] (end) = recorder health. events=taken from the event FIFO while recording; parsed=JSON-parsed (reducedEvents of them from a header/cookie-stripped copy; fallbackOriginalParse=reduced copy rejected and original parsed, expected 0); fastPath=suppressed network events (script loads and excludeResources URLs/MIME types) handled without a JSON parse; maxEventFifoDepth=deepest FIFO at a drain start (limit = fifoCap, 20000 while recording; unavailable = fixed 2000); maxDispatchLagMs=largest socket-arrival-to-take delay (maxLagArrivalAt=its arrival time); lagOver1s/lagOver5s=events taken 1 s/5 s or more after arrival; maxDrainGapMs=longest pause between recorder drains; parseMs/fastPathMs=time spent parsing/fast-handling (event retrieval excluded); asyncLossSinceStart=events lost during recording. Large lag means recording itself may have shifted waits and element searches; compare with an unrecorded run before tuning timing from this log.
- fifoByteCap = the communicator FIFO byte cap while recording (LenB of retained event strings; default 32 MiB, raised to 128 MiB while recording; Collection/Variant overhead not included). maxFifoBytes = peak LenB held during this recording. fifoOverflow=n (byBytes=m): m of the n evictions happened because the byte cap, not the count cap, was reached.
- asyncLossSinceStart (transportOversize=n) = how many of the lost events were dropped at the 5 MiB transport receive cap; such requests never reach the timeline and are absent from [REQ-UNPAIRED]. fifoOverflow=n = queued events the communicator evicted, oldest first, because its event FIFO reached its count or byte limit (included in the asyncLossSinceStart total, not added to it); unavailable means the communicator does not expose that counter.
- [FIFO-PHASE] (diagnostic) marks navigate and its settle: nav-begin (just before browsingContext.navigate is sent), nav-end (response received; no recorder drain runs while it is awaited), url-stable-end, spa-end, settle-begin (settle of an adopted navigation), settle-error. overflowDelta = events the communicator FIFO evicted since the previous mark, overflowTotal = since recording started, depth = FIFO depth at that moment (not at a drain start). A nonzero delta locates the phase in which eviction happened; it does not identify which events were evicted.
- [FIFO-PHASE] phase=manual-drain (during manual recording) or phase=drain (elsewhere) is written after a recorder drain only when the FIFO evicted events since the previous such line; overflowDelta counts those evictions, so these lines show when eviction happened, including between the navigate/settle marks (whose deltas are counted separately). At most 40 such lines per recording.
- asyncLossSinceStart other causes, listed only when nonzero: parsedOversize=events larger than the 512 KiB parsed-event limit, discarded without parsing; malformed=events that were not valid JSON; dispatch=events parsed but whose handler failed. The listed causes need not add up to the total. A lost network terminal event leaves its request open in [REQ-UNPAIRED].
- critical= (always shown with a nonzero loss) counts lost events the wrapper itself depends on: browsing-context created/destroyed, navigationStarted, download, file dialog, or events whose method could not be read. critical=0 means context tracking, download capture and file-dialog capture lost nothing; SPA idle waits count Fetch/XHR inside the page and do not depend on these events. Not covered by critical: network responses used by ArmNetworkSignal and by the HTTP status of ExecuteNavigateAndGetStatus, so a wait ending signal=net:miss next to a nonzero loss may have lost its response.
- navPollPauses (in [RECORDER-QUEUE-STATS]) counts top-level navigations during which manual [SPA-ACT] DOM sampling paused, from browsingContext.navigationStarted until the new document's READY/domContentLoaded/load (or a Back/Forward cache restore, the context closing, or a download starting). No [SPA-ACT] is sampled during a pause; user actions and network lines continue. navPauseTimeouts counts pauses that reached the 30 s cap. pollQueryFailures counts manual sampling queries that failed or hit their 2 s bound, typically one per link click when the query was sent just before the navigation began; sampling simply retries, so these are not errors by themselves.
- [REQ-UNPAIRED] tracks request hops by (request id, redirectCount), including suppressed requests. Categories are exclusive: open-at-end=still had no observed terminal event/redirect advance when recording ended; other=no terminal event observed, but later evidence (such as the next redirect hop) showed the hop was no longer open.
- Known observation (Edge): a new top-level context opened by a rel=noopener / target=_blank link may never report network.responseCompleted for its document request although its domContentLoaded/load arrive (ctx=other:...). Such a hop stays open-at-end; by itself it is NOT evidence of an unfinished wait or a too-short timeout.
- [ERR]/[BLOCK] carry request id + normalized key; if fetchError omits its URL, the recorder falls back to the beforeRequestSent id->URL/key cache (including suppressed requests). Path/matrix assignment values such as ;ord=... or /_dc_unique_id=... are stripped to name= so volatile identifiers do not fragment keys.
- ctx= on [REQ]/[RES]/[ERR]/[BLOCK]/[NAV] appears only for events outside the recorder top-level context (CONFIG recorderCtx): ctx=(empty) = no browsing context, typically a Web Worker; its Fetch/XHR is invisible to idle consensus and never enters render-evidence checks. ctx=other:<first 8 chars> = another tab or frame. No ctx= = recorder context (if recorderCtx=unresolved, only (empty) is marked).
- [SPA-ACT] ends with n=<entries listed in this sample>; dropped=<mutation entries beyond the probe's 50-entry list> appears on overflow. Dropped content mutations still count as render evidence (render=DOM:(overflow), path unknown). [SPA-WAIT-END] changeOverflow= totals dropped entries for that wait; nonzero means its [SPA-ACT] lines are incomplete.
- [SPA-ACT]=sampled/coalesced DOM mutation burst (NOT an exhaustive event stream; absence does not prove no mutation)  [SPA-STABLE]=consensus  [SPA-WAIT-BEGIN/END]=one wait (END has achieved quiet + observed confirmation-window duration; neither is a safety-margin score)  [SUPPRESSED]=filtered-noise tally aggregated by normalized host+path; query presence '?' is retained but query parameter names/values are omitted; idle=skip|track. excludeScripts=True moves script loads (URL path ending .js/.mjs) into [SUPPRESSED]; script loads are not Fetch/XHR and never drive consensus
- [SPA-PROBE-INITIALIZING]/[SPA-PROBE-READY]=normal first-use/new-document lazy initialization. [SPA-PROBE-UNHEALTHY]/[SPA-PROBE-RECOVERED]=a probe already verified healthy in the same document was later missing/unhealthy and recovered. Unverified samples contribute NO stability evidence; READY/RECOVERED restart the full confirmation window. WAIT-END reports probeHealthy, probeInitializations, probeRecoveries, and detectedUnhealthyMs.
- leading [t] = when the recorder/wrapper processed or observed the line (VBA poll-based, ~100ms granularity; do not over-trust sub-100ms gaps). Event-derived lines ([REQ]/[RES]/[ERR]/[BLOCK]/[NAV]/console and net [SPA-SIGNAL-HIT]) also carry at=<sec>s = socket arrival time; [t] can lag at= by seconds when events queued faster than the recorder dispatched them (event bursts such as SPA boot, or long commands such as native key input). Order by [t]; use at= for event timing. minStableMs/maxTimeoutMs above are DEFAULTS; per-action effective values appear on each [SPA-WAIT-BEGIN].
- [SPA-SIGNAL-ARM/HIT]=completion-signal gate (type=dom|net|vis; Arm*Signal APIs). A HIT opens the gate and resets the consensus stability window. dom/vis quietAtHit is measured on the poll that detects the hit (~100ms). net HITs are event-triggered between polls, so quietAtHit=unknown; lastPolledQuietMs/sampleAgeMs are diagnostic samples only and MUST NOT be treated as quiet at the network event. [SPA-NET-TO-CONTENT] is the earliest content mutation at/after the armed net response's completion lower bound. A response completes within [lo, hi]: lo = request timings responseEnd (header receipt for streamed bodies), hi = event arrival mapped to the page clock. relation=AFTER (mutation after hi) or INDETERMINATE (inside the interval; order not determinable); delayMs=min..max is completion-to-mutation delay, widthMs=hi-lo; observedMs is only HIT-to-poll observation delay; owner is not asserted. Gated waits carry signal=<armed types> on BEGIN and hit|miss on END.
- A net arm rejects responses whose socket arrival predates ARM ([SPA-SIGNAL-STALE-SKIP]) and ignores OPTIONS by default ([SPA-SIGNAL-METHOD-SKIP]); requestMethod can restrict to a specific method. These checks do not prove a post-arm response was caused by the intended action.
- UseTrustedClick=True: [TRUSTED-HITTEST] hit=0 reason=zero-box means the target had no layout box. [TRUSTED-HITTEST-WAIT] shows the bounded re-test (outcome=laid-out: trusted click sent; timeout: node-addressed synthetic fallback follows; changed: the new miss reason, e.g. covered, is handled as usual).
- [TRUSTED-FRAME-HITTEST] reports ancestor depth and elapsed time for the cross-context hit-test; outcome=blocked is a confirmed miss, outcome=indeterminate must not trigger synthetic fallback. Protocol/transport errors propagate; no URL/index approximation is used.
- A net arm rejects responses from another or empty browsing context ([SPA-SIGNAL-CTX-MISS]); ArmNetworkSignal allowContextless:=True additionally accepts empty-context (e.g. Web Worker) responses, logged as ctx=(empty) | contextlessOptIn=true | attribution=unverified because such a HIT cannot be tied to the owner tab.
- If a net HIT occurs before SPA-WAIT-BEGIN, the net gate is already open when the wait starts. The wait's stability window starts at SPA-WAIT-BEGIN (after the HIT), so no separate HIT reset is needed. SPA-NET-TO-CONTENT is NOT measured for such a HIT. Completion then relies on the idle/DOM-quiet/probe state observed during the wait; the net gate itself does NOT link that HIT to any specific render.
- For dom signals, count= is the cumulative number of MutationRecords observed by the armed MutationObserver from ARM until the polling cycle that first detects the HIT. The observer watches the subtree of the single target node resolved at ARM (the FIRST node matched by xpath=). Attribute mutations are included only when the ARM line shows attributes=true. count= is NOT the number of matched elements, rendered rows, page-wide mutations, or mutations attributable only to the subsequent action.
- stableWindowMs is elapsed time since the most recent of: wait start, a poll that observed the combined idle/quiet condition as false, or an explicit reset (dom/vis HIT; net HIT at the first poll that observes it, not its event timestamp; probe READY/RECOVERED; navigation reset; probe missing/unhealthy detection). It is NOT an exact post-threshold dwell time or a safety margin; the true condition may have become satisfied between polls.
- signal miss at TIMEOUT = the armed signal never arrived (selector/pattern error, action never fired, or the site produced no change). signal hit at TIMEOUT = signal arrived but post-signal quiet never settled. [SPA-SIGNAL-LOST] = navigation destroyed an armed dom/vis observer mid-wait; the gate stays closed (fail-safe) so that wait ends TIMEOUT with miss.
- At STABLE each tracked json/API seen in the wait's browsing context is checked against the latest observed content render using its completion interval [lo, hi]. [SPA-CONSENSUS-SUSPECT]=at least one response completed inside probe observation with NO content render at/after lo -> the STABLE may be premature (firstJson=<key>@<sec> is the earliest such response; note is advisory). [SPA-CONSENSUS-UNRESOLVED] verdict=INDETERMINATE (latest render inside [lo, hi]) or UNOBSERVED (no render seen, but the response may have completed before the probe started observing) = render order cannot be determined; it is NOT a failure and NOT a suspect. No line = every response had a render after hi. [SPA-CARRYOVER-NOTE]=after a SUSPECT only, the IMMEDIATELY next wait in the same browsing context showed a content render that MAY be that previous action's delayed paint. All are heads-up markers: no owner is asserted, consensus is unchanged. Confirm with an armed re-run (see section 3).
- BODY STORE is separate from the 5000-line timeline ring. With no explicit body patterns, JSON retrieval/logging requires BOTH the recorder top-level browsing context and Sec-Fetch-Site same-origin/same-site/none. Child-frame, cross-site, and unknown-context/site bodies are not pulled into the log. Explicit AddBodyCapturePattern entries act as the body allow-list and may intentionally override those defaults. The browser-side BiDi collector may still temporarily retain other data until cleanup.
- BODY maxPerMethodKeyMime uses an internal method + fragment-free full URL + MIME identity, separate from the public normalized key. Query values remain private but different query values count as distinct BODY capture identities; repeated requests to the same URL still share the cap.
- [BODY] may be REQUEST or RESPONSE; normalized=True means parseable XSSI/length-framed JSON was converted to a canonical json-frames envelope. Small payloads under losslessSourceMaxChars are normalized without lossy sampling. compacted=True means lossy AI structural reduction was applied (long strings summarized and/or large arrays/objects sampled). truncated=True means the final result still exceeded maxLoggedChars and only its prefix was written.
- normalized=True or compacted=True means BODY content is not byte-for-byte raw. AI normalization/compaction preserves structural/value samples; sourceChars is retrieved text length and loggedChars is final output length.
- BODY selection happens at Stop, not on arrival: up to maxCandidates metadata entries are kept and maxCount bodies are pulled by priority evidence (SUSPECT/UNRESOLVED response) > pattern (explicit AddBodyCapturePattern) > wait (arrived during a recorded SPA wait or within 1.5s before it) > other, newest first within a priority; output stays in arrival order. priority= and at= appear on [BODY]/[BODY-MISS]. at= is the socket arrival time (s); timeline [..s] stamps are recorder dispatch time and can lag arrival by seconds when events queued faster than they were dispatched.
- [BODY-SKIP] means getData was deliberately not called (redirect, oversize, per-identity cap, candidate-index cap, or unselected at Stop). [BODY-MISS] means a selected getData pull failed; unavailable commonly means data was not retained/was evicted. Missing body data must NOT be interpreted as an empty response body.
- [BODY-STATS] summarizes captured/normalized/compacted/truncated/miss/skip outcomes for quick review; detailed [BODY], [BODY-SKIP], and [BODY-MISS] lines remain authoritative.

## Analysis guide (for AI)

Using ONLY the data in a log, produce these four things for the site:

Using ONLY the data in this log, produce four things for THIS site:

Using ONLY the data in this log, produce three things for THIS site:

1) Network config suggestions

- IGNORE (bidi.AddIdleIgnoreNetworkPattern): background telemetry / high-freq APIs that

should NOT gate the SPA idle wait. IGNORE is non-destructive (the request still fires),

so it is the safe default for first-party telemetry (e.g. /log, generate_204, autocomplete).

- BLOCK (bidi.ExecuteEnableResourceBlocking): ONLY requests safe to kill (third-party

ads/analytics/trackers, or bulk resources not needed). BLOCK is page-altering. NEVER block

hosts that also serve app code/content (e.g. a CDN serving the page's JS), auth/SSO

endpoints, or anything page logic depends on. If unsure -> IGNORE, not BLOCK.

- Derive patterns from URLs ACTUALLY seen below (do not guess). '*' = wildcard "contains";

no '*' = literal substring. Do not over-broaden (use "/log?" literal, NOT "*/log*", which

would also match /login). Match what was observed (e.g. generate_204, not gen_204).

Timeline [REQ]/[RES] normalized keys preserve query parameter names but strip values (except

rpcids and operation-name action values), so patterns such as year= can be derived without

exposing the original query value.

[SUPPRESSED] intentionally aggregates more coarsely by normalized host+path plus query presence

only; use [REQ]/[RES] when query parameter names matter for a suggested pattern.

2) Wait-time assessment

- Consensus uses current network-idle + DOM-quiet>=minStableMs AND a poll-based

stable-window timer. stableWindowMs begins at the first sampled poll that satisfies the

combined condition after WAIT-BEGIN or after any false poll / explicit reset; unsampled

time never contributes to the confirmation window. Explicit resets include

dom/vis HIT; net HIT at the first poll that observes it, not its event timestamp;

probe READY/RECOVERED; navigation reset; probe missing/unhealthy detection.

Because the true threshold crossing occurs between polls, stableWindowMs is NOT an exact

post-threshold dwell time or a safety margin. Its amount above minStableMs is largely

polling phase/overshoot. Do NOT rank or tune waits from that difference.

- Probe health is fail-safe. Every SPA stability evaluation requires a freshly verified healthy

probe sample; navigation/unsampled periods contribute NO stability evidence. INITIALIZING/READY

is normal first-use/new-document setup. UNHEALTHY/RECOVERED is reserved for a probe already

verified healthy in the same document. READY/RECOVERED restart the full confirmation window.

At WAIT-END, probeHealthy=true is required for a trustworthy STABLE; otherwise flag error-state.

- detectedUnhealthyMs starts at the first OBSERVED unhealthy sample, not at the unknown instant the

probe may actually have disappeared. probeInitializations/probeRecoveries are diagnostics, not

failures by themselves. Do not infer total probe-absence duration from detectedUnhealthyMs.

- Check elapsedMs vs maxTimeoutMs (headroom). Any TIMEOUT/HALT = wait too short or a real stall.

- Discovery recording keeps GLOBAL network.responseCompleted subscribed through navigation URL-stability.

Use [REQ-UNPAIRED] open-at-end/other to classify remaining unmatched request hops.

- Long elapsed caused by slow server responses is NOT a threshold problem; do not raise

minStableMs for that. Infer server latency from the timestamp gaps between consecutive

[RES]/[NAV] lines (per-request dur is not recorded; see LEGEND).

- Gated waits ([SPA-WAIT-BEGIN] carries signal=): a TIMEOUT with signal=..:miss is NOT a

threshold problem -- do not suggest raising minStableMs for it; fix the armed selector/

pattern or the action instead. For vis HITs, quietAtHit is measured at poll time. For

net HITs, quietAtHit=unknown by design: lastPolledQuietMs/sampleAgeMs are stale-sample

diagnostics only and MUST NOT be used to infer a settle-to-render gap. If a

[SPA-NET-TO-CONTENT] line exists, delayMs=min..max bounds the delay from response completion

to the first content mutation; relation=INDETERMINATE means the order itself is not determinable.

observedMs is only the later poll-observation delay and may be much larger when polling or

recorder-queue work is delayed. A delayMs max near/above minStableMs is a warning/uncertain

zone, not proof of early completion. Prefer a stable content/visibility gate or a larger

per-action minStableMs when capture correctness matters. For dom HITs, quietAtHit is

structurally near zero because the hit itself is a mutation.

3) Settle-to-render suspicion check (early-STABLE warning; the tool pre-computes this)

- The tool already emits these advisory markers; you do NOT re-derive them by pairing:

[SPA-CONSENSUS-SUSPECT] = this wait hit STABLE while a tracked json/API it saw produced

no content render -> treat that STABLE as possibly premature (NOT clean for capture).

[SPA-CONSENSUS-UNRESOLVED] = the render order could not be determined from the network

completion interval (INDETERMINATE) or observation window (UNOBSERVED); not a suspect.

[SPA-CARRYOVER-NOTE] = the immediately next wait in the same browsing context then showed a content render that MAY be

the previous action's delayed paint. It is a heads-up, not an attribution.

- Deliberately NOT provided: an exact OWNER-ATTRIBUTED settle-to-render gap or a pairing

proving which json produced which render. Network completion is an interval, not a point:

[SPA-NET-TO-CONTENT] gives a delay range for an explicitly armed net signal, and

owner=not-asserted remains important.

- The check is adjacent-wait only: a hint lives for exactly ONE following wait, so a SUSPECT

with no NOTE in the very next wait is not chased further. Absence of a NOTE is not 'safe'.

- Absence of [SPA-CONSENSUS-SUSPECT] does NOT prove render safety, especially when the relevant

json/API response or net HIT occurred before SPA-WAIT-BEGIN. BODY STORE presence proves capture,

not response-to-render timing; do not use BODY ordering in this saved log as temporal proof.

- Before treating a SUSPECT firstJson as render-producing work, check whether it looks like

telemetry/beacon/browser-metadata traffic. If so, prefer an IGNORE suggestion for that

observed endpoint; idle=skip responses do not create SUSPECT state.

- For an app/content API SUSPECT/NOTE (do NOT just raise minStableMs on an ungated wait):

re-run with an explicit gate from observed lines to confirm and to get the real timing --

bidi.ArmContentSignal "<a stable, value-identifying xpath informed by [SPA-ACT]>"

and/or bidi.ArmNetworkSignal "<substring of the SUSPECT's firstJson key>".

[SPA-ACT] is sampled/coalesced rather than exhaustive; avoid dynamic IDs when the log

shows them changing across otherwise similar UI states. Prefer stable attributes.

With net+content armed, the HITs provide cleaner action-scoped evidence than ungated inference,

but they still do NOT prove that a specific network response caused a specific render.

Fallback: on a net-armed wait with no stable DOM selector, an observed

NET-TO-CONTENT delayMs max near/above minStableMs can justify a more conservative per-action

minStableMs, but include poll uncertainty rather than treating observedMs as exact.

- Beware a stale render tripping a naive gate: arming a bare content xpath can HIT on the

PREVIOUS action's late paint. Prefer a value-identifying selector for the expected content.

Per-line features to use: id (same id across a redirect chain), key (normalized endpoint),

idle (skip|track), [SPA-ACT] (sampled/coalesced DOM mutation evidence), [SUPPRESSED] (filtered-noise tally aggregated by normalized host+path plus query presence; each key carries idle=skip|track).

Exact-value rule for automation code: normalized URL key= entries such as name= may have had their values stripped; [NAV] fragments are redacted, and valueLen= is not input text.

Use [NAV-TARGET] when present for the caller-supplied navigation URL. For any missing URL values, fragments, or typed input text, ASK THE USER; do not silently omit, substitute, or infer them.

If BODY STORE is present, correlate RESPONSE to [RES] and REQUEST to [REQ] by the same ShortId + key. Treat [BODY-SKIP]/[BODY-MISS] as capture outcomes, not evidence that the HTTP body was empty. With default patterns, child-frame/cross-site/unknown-scope JSON is intentionally skipped; explicit body patterns are an opt-in allow-list override.

For multiplexed POST endpoints that reuse the same normalized key, one captured BODY is only one call sample. If additional calls are [BODY-SKIP] reason=cap or unselected, do NOT assume they used the same operation, payload, or response semantics.

A BODY with normalized=True is a canonical AI-oriented representation, not byte-for-byte raw. Small framed bodies below losslessSourceMaxChars are normalized without lossy sampling (compacted=False). compacted=True means some detail may be summarized/sampled; <LONG_STRING len=N>, __ai_omitted_items, and __ai_omitted_members explicitly mark that loss. __ai_envelope__=json-frames marks normalized XSSI/length-framed JSON, and __ai_embedded_json__ marks a JSON string expanded structurally; do not infer omitted values.

Use [BODY-STATS] as the quick outcome summary before inspecting individual BODY records.

4) Reconstruct manual actions from [USER-ACTION] as unverified hints

- Use element/ancestor/child/shadowHost attributes and visible text as locator candidates; verify against the live DOM and beware hidden duplicates.

- An id that looks generated (UUID-like, long hex, or long digit runs) may change on every page load; prefer visible text or stable attributes for such elements.

- class names are often shared by many elements, generated at build time, or changed by state (active, disabled). Use one only when id, text and other attributes do not single out the element, combined with them, and match a whole name: contains(concat(' ',normalize-space(@class),' '),' name ').

- Recorded clicks are real (trusted) mouse clicks, but ExecuteClick defaults to a synthetic element.click(). If a replayed click does not produce the change the recording shows after its CONFIRM ([SPA-ACT]/[NAV]), set bidi.UseTrustedClick = True for that click.

- href/src in [USER-ACTION] are resolved and sanitized, not literal DOM attributes. Never build an exact @href XPath from them; prefer ancestor IDs, visible text, or a distinctive path segment verified against the live DOM.

- Treat valueLen as a length only. selectedText is the capped visible label of a select choice (not its value attribute); review for personal data. Ask the user for exact typed input values and any full URLs required by replay.

- Only controls the user operated are logged. Values left at their defaults (year, range, options) are NOT in this log. If such a value affects the result, ASK THE USER; do not infer it from calendar labels or button text.

- A change event may fire on blur, during or after the next pointerdown. Infer editing order using earlier focusin/pointerdown clues and context; do not treat change order as keystroke order.

- For iframe actions, use ctx and ctxUrl as context hints; frameUrl may become a writer URL after document.open(), and neither URL alone proves a frame locator. Verify the live context tree before replay; a frameUrl does not form a cross-frame XPath. Timing proximity alone does not prove causality. Popup/new-tab actions are covered only for contexts listed by [USER-ACTION-SCOPE] status=added; switch to that ctx before replaying them. New popup windows outside the recorder top context are not covered.

JS dialogs ([USER-PROMPT-OPENED] lines are present) -- rules for replay code:

- Create the session with caps.SetUnhandledPromptBehavior svbaIgnore before driver.OpenBrowser. With the default behavior the browser dismisses the dialog before VBA can answer it.

- The action that opens a dialog does not return until the dialog closes, so ExecuteHandleUserPrompt cannot follow it. Arm the answer immediately before that action (the action just before [USER-PROMPT-OPENED]):

bidi.ArmUserPromptAnswer <accepted of the matching [USER-PROMPT-CLOSED]>[, "<prompt text>"]

<the action>

If Not bidi.WaitUserPromptAnswer() Then Debug.Print bidi.UserPromptAnswerStatus

bidi.DisarmUserPromptAnswer   ' also in the error handler, so no armed answer is left behind

- Copy accepted= only when the OPENED line shows handler=ignore. For handler=accept/dismiss the value came from the session setting; ask the user which answer is intended.

- Pass a text only for type=prompt whose CLOSED line has userTextLen. The log carries the length only: ASK THE USER for the text.

- ctx=other:... marks a dialog from a frame or another tab. An arm covers its tab and the frames that tab has when armed; for a dialog in another tab, pass that tab's context id as the third argument (contextId). An arm that no dialog consumes leaves the action waiting until its command timeout (Err 604) with the dialog still open.
