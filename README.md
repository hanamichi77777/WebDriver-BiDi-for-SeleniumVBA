# WebDriver BiDi for SeleniumVBA v8.4
![WebDriver BiDi for SeleniumVBA](image/pr_image.jpg)

This project is a WebDriver BiDi extension for **[SeleniumVBA](https://github.com/GCuser99/SeleniumVBA)** by @GCuser99.

It is not intended to replace SeleniumVBA, Playwright, Puppeteer, or Selenium itself.  
Instead, it focuses on extending SeleniumVBA with WebDriver BiDi capabilities, especially for modern third-party SPA sites where no explicit completion signal is available.

Modern SPAs such as React, Vue.js, and enterprise web applications often update the DOM asynchronously after network responses have completed. This makes traditional VBA automation fragile, because "request completed" does not always mean "page is ready."

To address this, the tool observes network activity, Fetch/XHR activity, DOM mutations, and quiet windows to infer when the page has become stable enough for the next automation step.

Since this project assumes concurrent use of classic SeleniumVBA methods and BiDi-based observation, the BiDi API surface is intentionally kept minimal.

## Discovery Log

![What You Do with BiDi](image/pr_image_workflow.png)

The Discovery Log is designed for third-party SPA sites where automation code cannot access an internal “ready” or “completed” flag.

It records network requests and responses, DOM mutation bursts, suppressed background noise, and stability diagnostics such as `domQuietMs` and `stableWindowMs`. During manual browser exploration, DOM activity is captured on the same timeline as network activity, making it possible to observe how a site changes around API calls and other asynchronous operations.

This makes it easier to determine which requests are relevant to an action, which background requests should be ignored for SPA-idle detection, which resources may be safely blocked, and whether the current wait thresholds are appropriate for the target site.

The structured log can also be provided to an AI assistant for analysis. By examining the sequence and timing of network activity, DOM updates, and stability decisions, the AI can help identify candidate completion signals, recommend suitable network, DOM, or visibility signals to arm, suggest noise-filtering or resource-blocking rules, and propose adjustments to the wait strategy.

The Discovery Log is therefore more than an execution log. It is a diagnostic and discovery tool for investigating how an unfamiliar third-party SPA behaves—and for discovering what should actually be waited for before reliable automation can be built.

### Why Record Manually

Automating an unfamiliar SPA usually stalls on two unknowns: which element to operate, and what marks the end of each action. The page's code is not yours, so there is no ready flag to read. Guessing either one leads to brittle locators and fixed delays.

A manual recording answers both from observation. You perform the workflow once in the browser with `Main09`, letting the page settle between actions. The resulting Discovery Log places each action you made (`[USER-ACTION]`, with the operated element's locator attributes) on the same timeline as the requests, DOM changes, downloads, and popups that followed it. From that record, an AI assistant can draft a VBA module whose locators come from the elements you actually operated, with a completion signal armed before each action that needs one.

The log is also how the result is verified. Run the generated module with recording enabled, and the new log shows whether each armed signal fired and whether any wait ended too early.

Step-by-step instructions, including which files to give the AI and what to tell it, are in the Wiki: **[Getting Started: Build an Automation Module from a Manual Recording](https://github.com/hanamichi77777/WebDriver-BiDi-for-SeleniumVBA/wiki#2-getting-started-build-an-automation-module-from-a-manual-recording)**.

## Validation Benchmarks

For validation, this project uses two challenging automation benchmarks: entering text into the ServiceNow login form and performing a flight search on Google Flights.

ServiceNow is frequently regarded as one of the more difficult Single Page Applications to automate because of its complex SPA behavior, extensive use of Shadow DOM, and asynchronous UI updates.

Google Flights provides another demanding benchmark. The validation scenario performs a one-way flight search from Sapporo to Paris, including interactions with dynamically generated destination suggestions, the fare calendar, and asynchronously updated search results.

These benchmarks verify that WebDriver BiDi for SeleniumVBA can reliably handle complex dynamic websites by detecting browser events and waiting for meaningful application-level completion signals rather than relying on fixed delays.

The ServiceNow validation code is contained in the `Main07` procedure, and the Google Flights validation code is contained in the `Main08` procedure.

---
## [Supported OS]
* **Windows11**
## [Supported Application]
* **Excel / Access**
## [Supported Browsers]
* **Edge / Chrome**
* *Firefox is not supported due to functional limitations.*

## Installation

Setup and import instructions, the getting-started guide, and the API reference are available in the **[Wiki](https://github.com/hanamichi77777/WebDriver-BiDi-for-SeleniumVBA/wiki)**.

## Scope and Limitations

* **SPA completion is inferred, not guaranteed.** The default idle consensus is based on observed network activity, Fetch/XHR counters, DOM mutations, and a quiet window. It cannot prove the target application's internal logical completion or rule out future delayed work.
* **Use explicit completion signals for important actions.** When a specific DOM rewrite or network response marks completion, arm `ArmContentSignal` and/or `ArmNetworkSignal` immediately before the action. A targeted signal is safer than relying on quietness alone. `ArmNetworkSignal` can also be armed before `ExecuteNavigateAndGetStatus` to gate the post-navigation wait; `ArmContentSignal` and `ArmVisibilitySignal` cannot, because navigation destroys their page-side observers.
* **This project is not intended for large-scale parallel browser execution.** It is optimized for precise control and observation of one browser, or a small number of sessions, rather than dozens or hundreds of concurrent browsers.
* **Bot and automation detection is out of scope.** Some sites show a bot check (for example an "Are you human?" challenge or a CAPTCHA) in a popup or an interstitial page when they detect an automated browser. This project does not bypass or answer such checks, and an action that is blocked by one does not complete. Other sites return degraded data instead of showing a check: Main08 passes `--disable-blink-features=AutomationControlled` only because Google Flights otherwise returns a degraded result list without any error. If a site interrupts automation with a bot check, treat it as unsupported.
* **Content drawn inside `<canvas>` cannot be targeted or waited on.** Map bodies, charts, and other canvas-rendered content are pixels, not DOM elements: they have no XPath, cannot be clicked as elements, and their drawing is not observed by DOM-based waits or by `ArmContentSignal` and `ArmVisibilitySignal`. There is no public API for coordinate-based clicks. `ArmNetworkSignal` can still gate on a response that feeds the canvas, but that does not prove the drawing has finished. Operate the DOM controls around the canvas (search boxes, buttons, lists) instead.
* **Operate the browser print dialog through classic SeleniumVBA.** Whether the print preview opened by `window.print()` is visible to BiDi depends on the browser and driver version. On Edge 154 it was not in `browsingContext.getTree`; on Edge 158 and Chrome 159 it is a top-level browsing context that `ExecuteFindWindowContextId` can find and read (observed 2026-12-11, read access only). The print-dialog workflow is maintained and tested on classic SeleniumVBA; see Architecture, "Contexts Outside the BiDi Browsing-Context Tree".
* **JavaScript dialogs need their answer set before the action.** With `svbaIgnore`, a click that opens `alert`, `confirm`, or `prompt` does not return while the dialog is open. `ArmUserPromptAnswer` before the click answers it; without a matching answer the click fails after its command timeout (Err 604, about 30 s) and the dialog stays open. An answer covers its tab and the frames the tab has when it is set, not other tabs.
* **Idle-ignore patterns require careful selection.** An overly broad `AddIdleIgnoreNetworkPattern` rule can exclude meaningful requests and cause an early `STABLE` result.
* **Limits of the manual action recorder.** The recorder sees what the page's DOM events report, not your intent.
  * Typed text is not recorded, only its length. Tell the AI what you typed.
  * A click that the page performs itself with `element.click()` is recorded in the same form as a click you made. Tell the AI which clicks were yours, or replay code may repeat the page's own clicks.
  * `alert`, `confirm`, and `prompt` dialogs are recorded with their type and your OK/Cancel choice; for `prompt`, only the length of the typed text is kept. `Main09` leaves dialogs open for you (`svbaIgnore`); with the default session setting the browser closes them at once.
  * After a frame is rewritten with `document.open()`, or after some popups load, the recorder's listeners are attached a moment later (about 0.1–0.5 s). An action within that gap may be missed, so let each page settle before operating it.
  * Not recorded: drag-and-drop drops, scrolling, hover, individual key presses (Enter, Tab, Esc), and typing inside rich-text (`contenteditable`) editors. A pointerdown with no click confirmation in the log can mean a drag, a scrollbar, or a text selection.
  * The log keeps labels, button text, the text of chosen options, and the start URL with its query. Review the whole log before sharing it.
  * `Shutdown` may print `BiDi CRITICAL: Shutdown could not confirm ... Shadow Unlocker ...` after a recording on a page with frames that did not answer the listener cleanup (`[USER-ACTION-CLEANUP-WARN]`). It means the Shadow DOM Unlocker could not be confirmed as restored in those frames; it does not by itself mean that the browser or the connection stopped. If no frame can explain it, check the Immediate Window output before it.
  * Other recorder observations (`focusin`, `actionable=(none)`, `noopener` popups, download status) are described in the Wiki under `StartDiscoveryLog`.
* **Trusted clicks are opt-in.** `ExecuteClick` uses the synthetic `element.click()` by default, while a recording captures real mouse clicks. Set `UseTrustedClick = True` only for sites that reject synthetic clicks (for example, the UI Testing Playground *Click* page reacts only to a trusted click). On Google Flights, trusted clicks caused the search results page to fail ("Oops, something went wrong") in 3 out of 3 runs. Whether a site breaks under trusted clicks cannot be detected in advance; compare runs with `True` and `False` and check the Discovery Log. File dialogs, new-context capture and downloads always use trusted clicks regardless of this setting. Likewise, `ExecuteInputValue` types with JavaScript by default; set `UseNativeKeys = True` only for sites that ignore JavaScript input (for example, a Power BI search box that shows the typed text but does not start a search).

---

## 📂 Procedure Overview (Sample Module: `BiDi_Sample`)

These descriptions are aligned with the `BiDi_Sample` module included in WebDriver BiDi for SeleniumVBA. The procedures are learning and diagnostic examples rather than permanent integration tests for the referenced public websites. Third-party URLs, XPath expressions, ARIA labels, extension folders, and observed network endpoints can change without notice. When adapting a sample, first identify the application's real completion condition, then update XPath locators, signal patterns, noise rules, and business-level verification accordingly.

### 1. Main01: Google Translate Extension Installation through WebDriver BiDi
This procedure is intentionally limited to one task: installing the unpacked Google Translate extension into the current Chrome automation session.

* **Runtime installation instead of startup injection:** Calls `ExecuteWebExtensionInstall`, which sends the W3C `webExtension.install` command after Chrome has started. The extension itself is not passed through `caps.AddExtensions` or `--load-extension`.
* **Why classic capabilities are not used:** Branded Chrome removed the `--load-extension` flag in Chrome 137. Therefore, the traditional startup-capability approach commonly shown in older Selenium examples is not a dependable route for this unpacked-extension scenario in current normal Chrome.
* **Required browser configuration:** The sample enables BiDi before connecting `BiDiCommandWrapper`. Current Chrome installs the extension without `--remote-debugging-pipe` and `--enable-unsafe-extension-debugging`; older Chrome/ChromeDriver builds may still need them.
* **Local source-path requirement:** Google Translate must already be installed in Chrome's `Default` profile. The sample picks the newest version folder containing `manifest.json` under the extension ID folder, so an extension update needs no code change; if none is found, it shows a message before starting the browser. For another profile, change `Default` in the path.
* **Easy diagnosis:** No navigation or SPA wait is performed. Failures are therefore normally attributable to the local path, the manifest, Chrome/ChromeDriver support, startup arguments, or enterprise browser policy rather than synchronization logic.
* **Result handling:** The raw BiDi response is written to the Immediate window. Because installation changes browser state, an ambiguous transport failure is not automatically retried.

### 2. Main02: Lazy-Load Scrolling with Best-Effort SPA Quiescence
This procedure demonstrates controlled scrolling on a page that appends content as the user moves downward.

* **Triggering lazy-loaded content:** `ExecuteLazyLoadScroll` repeatedly scrolls the page to provoke additional loading.
* **Practical completion assessment:** After scrolling, the wrapper evaluates observed Fetch/XHR activity, DOM mutations, and the stable window. This is a best-effort quiescence assessment; it does not prove that an infinite feed has been exhausted or that no future delayed work will occur.
* **Business-level verification:** After the wait, SeleniumVBA takes a DOM snapshot and counts article links. The count is useful as a manual verification result, not as a fixed expected value for the live site.
* **What to customize:** Replace the URL and final article XPath. If the site uses a dedicated “load more” response or a stable result container, consider arming an explicit network or content signal instead of relying on quietness alone.

### 3. Main03: Two-Stage Route Search, Resource Filtering, and Discovery Log
This procedure automates a live route-search workflow that requires two sequential button clicks across a page transition, while recording evidence that can be used to tune SPA synchronization.

* **Two different traffic controls:** `ExecuteEnableResourceBlocking` prevents matching requests from being sent, while `AddIdleIgnoreNetworkPattern` allows requests to continue but excludes matching background traffic from idle judgment. Blocking is stronger and can change page behavior; ignoring is appropriate for required but continuously noisy telemetry.
* **Focused diagnostic recording:** `StartDiscoveryLog` begins after the initial navigation and covers field input, the first search-button action, the resulting page transition, the second search-button action, responses, DOM mutations, and the final stability decision.
* **Action waits remain enabled:** The input and click operations keep their normal post-action waits because route fields, the intermediate transition, and final submission may trigger asynchronous work.
* **Intentional two-stage button sequence:** The prefix XPath (`starts-with`) clicks the first button. That action changes the page, after which another button with the exact ID appears and is clicked by the second call. These calls are not duplicate submissions against one unchanged element. When adapting the sample, verify that each XPath belongs to the intended page state before removing either action.
* **Covered button, intended click:** After the destination is typed, its suggestion list can cover the search button. The default synthetic click (`element.click()`) targets the button element itself, so the covering list does not intercept it. With `UseTrustedClick = True`, a pointer click at the button center would select the suggestion underneath; the hit test detects this, records `[TRUSTED-HITTEST] reason=covered` with the front element, and clicks the button itself instead, so the search still runs with the typed destination.
* **How to diagnose failure:** Inspect the Discovery Log before adding fixed delays. Determine whether the problem is an incorrect XPath, a transition that did not complete, relevant traffic excluded as noise, an untracked completion response, or a render that occurs after apparent network quiet.

### 4. Main04: Manual Login Wait Using URL and Post-Navigation Activity
This procedure opens a login page, lets the user authenticate manually, and waits for the browser to reach the expected authenticated URL.

* **No arbitrary `Sleep`:** `ExecuteIsUrlContains` repeatedly checks the current live URL while the wait engine also observes navigation and network activity until a match or timeout occurs.
* **Idle-aware success condition:** The sample uses `waitNetworkIdle=True`, so a matching URL alone is not treated as sufficient; the configured post-navigation activity must also reach the wrapper's wait conclusion.
* **Manual credentials by design:** Credentials are not automated. The user must submit the login form within the configured 30-second window.
* **Role in generated automation:** For sites with multi-factor authentication or new-device checks, place this pattern at the start of a generated module: the user logs in manually, and the automated steps begin after `ExecuteIsUrlContains` confirms the authenticated page. No credentials are kept in the code or the environment.
* **What to customize:** Replace the login URL, expected URL fragment, and timeout. If an identity provider keeps the same URL after authentication, use a stable authenticated DOM/content signal instead of URL matching.

### 5. Main05: Choosing Whether an Action Needs a Post-Action Wait
This procedure demonstrates that not every browser action needs the same synchronization policy.

* **Known synchronous actions:** Text entry and a color-button click use `waitForCompletion=False` on the Selenium test page because those specific actions are not expected to start relevant asynchronous work.
* **Asynchronous action retained:** The “Add Label” click keeps the normal wait and requests a 1000 ms stable window because it triggers a delayed DOM update.
* **One-shot verification:** `Debug.Assert` checks that the resulting element contains `Done!` after the action wait. This is a business-level assertion, not another polling loop.
* **Adaptation rule:** Disable the post-action wait only when the target application's behavior is known. Using `False` merely to increase speed can reintroduce race conditions.

### 6. Main06: Iframe Browsing-Context Discovery without Selenium Frame Switching
This procedure targets an element inside an iframe by passing a WebDriver BiDi browsing-context ID directly to the action.

* **Context discovery by URL:** `GetIframeContextIdByUrl` searches the current context tree for a child frame whose live URL contains the supplied fragment.
* **Explicit action scope:** The returned context ID is passed to `ExecuteClick`, so the lookup and click run in that frame without changing SeleniumVBA's active frame.
* **What to customize:** Replace the top-level URL, iframe URL fragment, and in-frame XPath.
* **How to diagnose failure:** Check the frame's actual post-navigation URL and hierarchy. Redirects, dynamically generated URLs, and additional nesting can make an old fragment stop matching.

### 7. Main07: Consent Auto-Clicker, Shadow DOM, and Explicit Network Gate
This procedure is the ServiceNow validation scenario and combines several features needed for a difficult third-party SPA.

* **Blocking an unneeded overlay:** Before navigation, `ExecuteEnableResourceBlocking` blocks WalkMe (`cdn.walkme.com`, `ec.walkme.com`), an in-app guidance overlay that the login flow does not need. Without the block the sample halted intermittently; with it, the Immediate Window shows `CDP ResourceBlocking [BLOCK]` for the WalkMe script.
* **Pre-navigation auto-clicker:** `ExecuteRegisterAutoClicker` is registered before navigation so the browser-side helper can dismiss the consent banner as soon as it appears.
* **Shadow DOM interaction:** `ExecuteClick "//*[@id='utility-sign-in']//button", searchShadow:=True` locates the sign-in button inside encapsulated web components with a single XPath. The wrapper descends through every ShadowRoot recursively. The same `searchShadow:=True` parameter is available on every API that takes an element XPath, including `ExecuteRegisterAutoClicker`, `ArmContentSignal`, and `ArmVisibilitySignal`.
* **Arm-then-act network gate:** `ArmNetworkSignal "metadata/application"` is called immediately before the Shadow DOM click. The one-shot signal belongs to the next action wait and helps bridge the transition into the sign-in experience.
* **End-to-end diagnostic log:** Recording starts before registration and navigation, allowing the log to preserve the consent action, navigation, armed response, mutation tail, and final username input.
* **Site-specific details:** The consent XPath, Shadow DOM XPath, username XPath, and network pattern are observations from the current ServiceNow implementation, not universal authentication signals.

### 8. Main08: Google Flights Heavy SPA Stress Sample
This procedure demonstrates how multiple synchronization techniques can be combined on a highly reactive live SPA.

* **Plain locators:** The sample favors ARIA roles and accessible labels over obfuscated CSS classes and sets `--lang=en`. Google keeps hidden duplicates of some controls (for example a second, 0×0 "Done" button); an action whose XPath matches several elements uses the first visible match, so the XPaths need no `[last()]`, `aria-hidden` filters, or positional indexes.
* **Date by meaning, not position:** The departure date is one week from today. The sample builds it with `Format$(Date + 7, "yyyy-mm-dd")` and selects the calendar cell by its `data-iso` attribute instead of counting grid cells.
* **Default click mode:** The sample runs with the default synthetic clicks. With `UseTrustedClick = True`, Google Flights showed "Oops, something went wrong" on the results page, and enabling trusted clicks on only some of the clicks still broke the "Cheapest" recalculation.
* **Active-element-aware input:** `ExecuteInputValue` uses the wrapper's active-element-aware input flow to clear, type, and validate values while the framework may replace controls.
* **Traffic classification:** Non-essential resources are blocked, while required background requests are merely ignored for idle judgment. The Discovery Log remains the evidence source for revising both lists.
* **Suggestion-selection gates:** Immediately before clicking the Sapporo suggestion, the sample arms `rpcids=tDoGIe`; immediately before clicking the Paris suggestion, it arms `rpcids=BVAT3`. Each click also requests a 1000 ms stable window. These signals were discovered from the current live workflow and may change independently.
* **Calendar and result gates:** Before opening the departure calendar, the sample arms the `GetCalendarPicker` network signal and the visibility signal `//div[@data-gs]`. Before pressing Search, it arms `GetShoppingResults`. All `Arm*` signals are one-shot observations rather than stable public APIs.
* **Live-site limitations:** City suggestions, calendar-cell attributes, button labels, endpoint names, consent state, locale, and account state may change. Update XPath locators and signals from a fresh log instead of adding arbitrary delays.
* **Expected outcome:** The example demonstrates a robust diagnostic strategy, but it cannot guarantee immunity from future Google UI or backend changes.

### 9. Main09: Manual Discovery Log Recorder
This procedure records the initial page load and the manual browser actions that follow in a single Discovery Log. It is the starting point described in [Why Record Manually](#why-record-manually); the step-by-step guide is in the Wiki.

* **Target URL:** An input box asks for the URL at startup (default: `https://note.com/`), so no code change is needed to record another site.
* **Recording starts before navigation:** `StartDiscoveryLog` is called before `ExecuteNavigateAndGetStatus`, so the log shows whether the page keeps loading data or rendering after the load event. The start URL is recorded as `[NAV-TARGET]` exactly as entered.
* **Elements you operate:** `captureUserActions:=True` records each click, focus, and change as a `[USER-ACTION]` line with the element's locator attributes, so an AI can build XPaths from the log. ARIA widgets such as `role="treeitem"`, `switch`, or `slider` are recognized as the operated element. Elements without an `id` that sit among same-tag siblings also get their position (`sibling=2/3`), and a non-breaking space in their text is shown as ` `.
* **Popups, new tabs, frames, and downloads:** Actions in frames, in popups and new tabs opened from the target page, and downloads started during the recording appear on the same timeline. A page shown again with the browser's Back button is marked `[USER-ACTION-RESTORED]`.
* **Slow pages do not stall the recorder:** DOM sampling pauses while the page navigates, so actions and network lines keep their timing even when a server takes several seconds to respond.
* **Heavy pages are recorded without loss:** While recording, the event buffer is enlarged (20,000 events / 128 MiB) and restored when the recording ends, so a page that loads thousands of resources at once does not lose events. Should a page still exceed it, the lost count appears as `asyncLossSinceStart` in `[RECORDER-QUEUE-STATS]`, and `gapNumbers` in `[USER-ACTION-STATS]` reports any missing action.
* **JavaScript dialogs:** The session is created with `svbaIgnore`, so `alert`, `confirm`, and `prompt` stay open for you to answer. The log records the type and your choice (`[USER-PROMPT-OPENED]`/`[USER-PROMPT-CLOSED]`), and DOM sampling pauses while a dialog is open.
* **Ending the recording:** A separate STOP tab ends the recording when you click **STOP RECORDING** or close the tab. Nothing is added to the target page. `MAX_RECORDING_SECONDS` (default: 300) is only a safety limit.
* **Filtering is not blocking:** `excludeImagesAndCss=True` removes common image/CSS entries from the saved diagnostic stream; it does not prevent those resources from loading in the page.
* **How to use the result:** Use `discovery_log.txt` to decide what should be blocked, ignored, armed, or verified. Do not choose a completion signal from its name alone; confirm its timing and relation to the resulting DOM change.

### 10. Main10: Content-Signal Gate for the Settle-to-Render Gap
This procedure demonstrates `ArmContentSignal` for cases where a response settles before an existing results container is rewritten.

* **Arm-then-act pattern:** The sample arms the existing target `//*[@id='table-body']` immediately before each year click. The next relevant SPA wait is gated on observing that subtree change in addition to the normal idle conditions.
* **Existing-target requirement:** The target XPath must already exist when armed. This signal is not appropriate for an element that is created only after the action; choose an existing parent container or another completion signal instead.
* **One-shot consumption:** Each armed signal is consumed by the next relevant wait, so the sample must re-arm before the second year click.
* **Fail-fast configuration:** A missing target at arm time raises immediately, exposing a mistyped or obsolete XPath instead of silently creating a meaningless wait.
* **Noise filtering:** Known background telemetry is ignored for idle judgment so unrelated traffic does not prevent the content-gated wait from settling.
* **What to customize:** Choose a stable existing subtree whose rewrite genuinely marks business completion. Avoid broad ancestors that also mutate for animations, clocks, advertisements, or unrelated telemetry.

### 11. Main11: Short-Lived File Input Selection with an Application-Level Completion Gate
This procedure demonstrates the file-selection path for applications that create an `input[type=file]` only when the user clicks a visible trigger and remove that input immediately after opening the file chooser.

* **Self-contained sample file:** SeleniumVBA creates `sample.txt` at runtime with `SaveStringToFile`, so the example does not depend on a separately prepared local test file.
* **HTTPS test fixture:** The sample uses the project's public GitHub Pages file-dialog probe rather than a local `file://` fixture. The page provides a reproducible top-level HTTPS environment for the short-lived file-input pattern.
* **Trigger element instead of file-input XPath:** `ExecuteSetFileSelectionViaDialog` receives the XPath of the visible file-selection button. The underlying `input[type=file]` does not need to remain discoverable in the DOM; the page creates it, calls `input.click()`, and removes it immediately.
* **BiDi-based file selection:** The wrapper captures `input.fileDialogOpened`, obtains the event's element SharedReference, and uses `input.setFiles` to apply the requested local file.
* **Application completion is separate from file selection:** A successful `input.setFiles` command confirms browser-side file selection, but it does not prove that the target application has accepted or finished processing that selection. The sample therefore arms an explicit completion signal before starting the composite action.
* **Arm before act:** The test page exposes `#done` only after its file-input `change` handler runs, so `ArmVisibilitySignal "//*[@id='done']"` is armed before `ExecuteSetFileSelectionViaDialog`. On a real application, replace this with the network, content, or visibility condition that genuinely represents application completion.
* **The trigger click does not consume the completion signal:** Opening the file dialog is only an intermediate step of the composite operation. The wrapper therefore does not perform the normal SPA completion synchronization after the trigger click; the armed one-shot signal is preserved until after `input.setFiles`, when the application-side result can actually occur.
* **Discovery Log as the adaptation tool:** When applying this pattern to an unknown site, use the Discovery Log to observe what happens after file selection and identify a reliable `ArmNetworkSignal`, `ArmContentSignal`, or `ArmVisibilitySignal`. Prefer a signal causally tied to the selected file over broad background activity or arbitrary delays.
* **Chromium-specific native-picker suppression:** On Edge/Chrome, CDP is used internally only to suppress the native file chooser without intentionally generating a cancel operation. WebDriver BiDi remains responsible for `input.fileDialogOpened` and `input.setFiles`.
* **What to customize:** Replace the probe URL, trigger XPath, and completion signal when adapting the sample to a real application. The key rule is that the completion condition should represent application acceptance or completion, not merely successful execution of `input.setFiles`.

### 12. Main12: Unified Correlated Multiple-Download Observation and Destination Control

This procedure demonstrates the unified WebDriver BiDi download API using a reproducible GitHub Pages fixture. It dispatches three independent browser-download triggers, correlates each `browsingContext.downloadWillBegin` with its matching `browsingContext.downloadEnd`, waits for all accepted transactions to reach a terminal state, records the signal chain in the Discovery Log, and returns one batch-shaped `Dictionary`.

* **HTTPS multiple-download fixture:** The sample uses the project's public GitHub Pages download probe at `docs/download-probe/index.html`, published as `https://hanamichi77777.github.io/WebDriver-BiDi-for-SeleniumVBA/download-probe/`. The current fixture exposes three deterministic triggers: `#download-a`, `#download-b`, and `#download-c`, producing `bidi-batch-A.bin`, `bidi-batch-B.bin`, and `bidi-batch-C.bin`.
* **Explicit destination folder:** The sample resolves `.\download-sample` through SeleniumVBA's `ResolvePath(..., False)`, creates the folder when necessary, and passes it to `SetDownloadFolder`. `SetDownloadFolder` performs its own API-boundary path normalization and existence check before sending `browser.setDownloadBehavior`.
* **One unified API for one or many downloads:** `ExecuteDownloads` accepts either a single XPath String or a collection/array of trigger XPaths. Main12 passes an array containing the three download triggers. A single download uses the same API and the same result structure, for example `ExecuteDownloads("//*[@id='download-a']")`. There is no separate single-download execution path.
* **All trigger XPaths are resolved before dispatch:** The wrapper resolves every requested XPath before arming the download batch. If an XPath cannot be resolved, the operation fails before any download trigger is clicked, avoiding a partially dispatched batch.
* **Sequential trusted clicks, overlapping download lifetimes:** Trigger clicks are dispatched sequentially and exactly once through the trusted-click path; a trigger whose center is covered by another element falls back to a synthetic click, which the Discovery Log records as `[TRUSTED-HITTEST]`. The wrapper does not wait for each transfer to finish before dispatching the next trigger, so previously started downloads may still be running while later triggers are clicked. Ambiguous or failed click outcomes are not handled by replaying the trigger.
* **Per-download correlation:** Each accepted `downloadWillBegin` becomes an individual transaction inside the returned `downloads` Dictionary. When the browser provides a usable download identifier, it can be used for correlation. When it does not, the wrapper can correlate by owner browsing context plus navigation identity. Main12 displays each transaction's correlation key, `correlationMode`, `suggestedFilename`, terminal `status`, and browser-reported `filePath`.
* **Batch-shaped result for both one and many downloads:** The outer result includes `status`, `expectedCount`, `dispatchCount`, `startedCount`, `terminalCount`, `completeCount`, `canceledCount`, and `downloads`. The same outer structure is returned even when only one trigger XPath is supplied.
* **Batch terminal semantics:** The batch result is `complete` only when every accepted download reports `complete`. If one or more accepted downloads reach the browser-reported `canceled` terminal state, the batch returns normally with `status="failed"` and the corresponding canceled count. Structural failures such as missing start events, event loss, an unexpected number of started downloads, completion timeout, click failure, or a filename collision raise an error instead of being converted into an ordinary canceled result.
* **Owner-context isolation:** A download batch belongs to one browsing context. Download events from foreign browsing contexts are ignored rather than being mixed into the active batch.
* **Same-filename collision protection:** Multiple accepted downloads in the same batch must not report the same non-empty `suggestedFilename`. The wrapper treats that condition as a structural filename-collision error because concurrent downloads targeting the same destination path may overwrite an earlier artifact even when the browser reports the protocol transactions as complete. Once such a collision is observed, remaining trigger clicks are not dispatched.
* **Discovery Log preserves the complete signal chain:** `StartDiscoveryLog` is called before navigation and `StopAndSaveDiscoveryLog` after the batch result is obtained. This preserves lines such as `DOWNLOAD-BATCH-ARM`, `DOWNLOAD-BATCH-START-ACCEPTED`, `DOWNLOAD-BATCH-END-MATCHED`, filename-collision diagnostics, context-mismatch diagnostics, and other structural failure information even when Immediate-window debug output is not being relied upon. The log shows only the file name in `filepath=` on `[DOWNLOAD-END]` and `[DOWNLOAD-BATCH-END-MATCHED]`, so it can be shared without revealing local folders; the Immediate Window and the returned `filePath` keep the full path.
* **Browser-authoritative terminal status:** Each transaction's `status` comes from its matching `downloadEnd`. Values such as `complete` or `canceled` are treated as the browser's terminal report; the sample does not infer a more specific reason for cancellation.
* **Browser-reported filepath only:** Each transaction's `filePath` is displayed as reported by WebDriver BiDi. The sample does not treat that value as proof that the file currently exists on disk, has a particular size or hash, or will never be renamed, replaced, or removed by another process.
* **Cleanup of browser-side download policy:** After displaying the batch result, `ClearDownloadBehavior` explicitly restores the browser's default download behavior. `Shutdown` also retains a best-effort cleanup path if a wrapper-owned download override is still active.
* **What to customize:** Replace the probe URL, trigger XPath or XPath array, destination folder, and timeouts when adapting the sample. For multiple downloads, use independent triggers whose expected files have distinct filenames. Use a single String XPath when only one download is expected; no separate download method is required.

### 13. Main13: Correlated New Tab / New Window Capture and Explicit Context Ownership
This procedure demonstrates capturing a newly created top-level browsing context after one trigger click, identifying whether it is a tab or a separate window, and explicitly controlling which top-level context is treated as the wrapper's main context.

* **HTTPS new-context fixture:** The sample uses the project's public GitHub Pages probe at `https://hanamichi77777.github.io/WebDriver-BiDi-for-SeleniumVBA/new-context-probe/`. The page provides separate `#open-tab` and `#open-window` triggers so tab and window creation can be exercised deterministically.
* **Resolve, arm, then click exactly once:** `ExecuteOpenNewContext` resolves the trigger element before arming capture, snapshots the current top-level context tree, then performs one trusted click and waits for `browsingContext.contextCreated`. A timeout or ambiguous outcome does not cause the trigger to be replayed.
* **Owner correlation:** When `originalOpener` is present, a new top-level context is accepted only when its opener is the owner context that was armed or another frame in the owner's tab. The second case covers pages where a button in one frame opens the window through a script in a sibling frame, as on the Japan Customs trade statistics search. The result's `openerScope` reports `owner` or `same-tab`. Contexts opened by other tabs are ignored. If `originalOpener` is unavailable, the wrapper falls back to identifying a context that did not exist in the pre-click top-level baseline.
* **Ambiguity is rejected rather than guessed:** If more than one new top-level context matches the single trigger, the operation fails instead of arbitrarily choosing one. Capture also fails if relevant lifecycle events are lost after the arm boundary or if the candidate context is destroyed before capture completes.
* **Tab/window classification from `clientWindow`:** The returned `Dictionary` reports `kind` as `tab` when the captured context shares the owner's `clientWindow`, `window` when it has a different `clientWindow`, and `unknown` when the browser does not provide enough information. The result also exposes `context`, `url`, `originalOpener`, `clientWindow`, `ownerContext`, `ownerClientWindow`, `correlation`, `candidateCount`, `foreignIgnored`, and `openerScope`.
* **Captured does not mean silently retargeted:** Opening a new context does not automatically replace the wrapper's pinned main context. The sample closes the captured tab directly by context ID, reads the new window's title with `ExecuteGetTitleByContextId`, explicitly pins that window with `SetMainContextId`, then restores the original owner context before closing the window.
* **What to customize:** Replace the probe URL, trigger XPaths, and timeouts when adapting the sample. Keep the one-trigger/one-new-top-level-context contract; if one action intentionally opens multiple tabs or windows, use an application-specific strategy rather than treating the result as a single captured context.


---
