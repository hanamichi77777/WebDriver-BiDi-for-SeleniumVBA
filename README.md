# WebDriver BiDi for SeleniumVBA v9.1
![WebDriver BiDi for SeleniumVBA](image/pr_image.jpg)

This project is a WebDriver BiDi extension for **[SeleniumVBA](https://github.com/GCuser99/SeleniumVBA)** by @GCuser99. It does not replace SeleniumVBA, Playwright, Puppeteer, or Selenium; it adds WebDriver BiDi capabilities to SeleniumVBA, especially for third-party SPA sites that offer no explicit completion signal.

On modern SPAs (React, Vue.js, enterprise web applications), "request completed" does not always mean "page is ready." The wrapper observes network activity, Fetch/XHR, DOM mutations, and quiet windows to infer when the page is stable enough for the next step. The division of work is simple: **BiDi operates and waits; SeleniumVBA reads the values.** The BiDi API is therefore kept small.

## Discovery Log

![What You Do with BiDi](image/pr_image_workflow.png)

The Discovery Log records requests and responses, DOM mutation bursts, suppressed background noise, and stability diagnostics on one timeline. It shows which requests belong to an action, which background traffic to ignore or block, and whether the wait thresholds suit the site. The log is written to be handed to an AI assistant, which can propose completion signals to arm, noise and blocking rules, and wait adjustments.

**Record manually, then let an AI write the module.** Run `Main09`, perform the workflow once in the browser, and stop the recording. Each action you made (`[USER-ACTION]`, with the operated element's locator attributes) appears on the same timeline as the requests, DOM changes (including those inside iframes, `[SPA-ACT-FRAME]`), downloads, and popups that followed it. An AI can draft a VBA module from that log, with locators taken from the elements you operated and a completion signal armed before each action that needs one. Run the generated module with recording on, and the new log shows whether each signal fired.

Step-by-step guide: **[Getting Started: Build an Automation Module from a Manual Recording](https://github.com/hanamichi77777/WebDriver-BiDi-for-SeleniumVBA/wiki#2-getting-started-build-an-automation-module-from-a-manual-recording)**.

## Validation Benchmarks

Two demanding live sites are used for validation: the ServiceNow login form (complex SPA behavior, extensive Shadow DOM, asynchronous UI updates; `Main07`) and a one-way flight search from Sapporo to Paris on Google Flights (dynamic suggestions, fare calendar, asynchronously updated results; `Main08`). Both wait for application-level completion signals instead of fixed delays.

---
## [Supported OS]
* **Windows11**
## [Supported Application]
* **Excel / Access**
## [Supported Browsers]
* **Edge / Chrome**
* *Firefox is not supported due to functional limitations.*

## Installation

Setup and import instructions, the getting-started guide, and the API reference are in the **[Wiki](https://github.com/hanamichi77777/WebDriver-BiDi-for-SeleniumVBA/wiki)**.

## Scope and Limitations

* **SPA completion is inferred, not guaranteed.** Idle consensus cannot prove the application's internal completion or rule out later delayed work.
* **Use explicit completion signals for important actions.** Arm `ArmContentSignal`, `ArmNetworkSignal`, or `ArmVisibilitySignal` immediately before the action. Only `ArmNetworkSignal` can gate `ExecuteNavigateAndGetStatus`, because navigation destroys the page-side observers of the other two.
* **Not for large-scale parallel execution.** It targets one browser or a few sessions.
* **Bot checks are out of scope.** CAPTCHAs and similar checks are not bypassed; treat such sites as unsupported. (`Main08` passes `--disable-blink-features=AutomationControlled` only because Google Flights otherwise returns degraded results without an error.)
* **`<canvas>` content cannot be targeted or waited on.** Operate the DOM controls around it instead.
* **JavaScript dialogs need their answer set before the action** (`ArmUserPromptAnswer`); otherwise the click fails after about 30 s (Err 604) and the dialog stays open.
* **Idle-ignore patterns must be narrow.** An overly broad `AddIdleIgnoreNetworkPattern` can cause an early `STABLE`.
* **The manual recorder sees DOM events, not intent.** Typed text is kept only as its length, clicks the page makes itself look like yours, and drops, scrolling, hover, and single key presses are not recorded. Review the log before sharing it; it keeps labels, option text, and the start URL.
* **Trusted clicks and native keys are opt-in** (`UseTrustedClick`, `UseNativeKeys`). Use them only on sites that reject synthetic input; on Google Flights trusted clicks broke the results page.

The full list of recorder notes is in the Wiki under **[Recording the elements you operate](https://github.com/hanamichi77777/WebDriver-BiDi-for-SeleniumVBA/wiki#recording-the-elements-you-operate)**.

---

## 📂 Sample Procedures (`BiDi_Sample`)

The procedures are learning and diagnostic examples, not permanent tests of the public sites they use; URLs, XPaths, and endpoints can change without notice. Each procedure is explained by the comments in its code.

The numbers are names, not a reading order. Start with `Main09`: record your own steps, write (or let an AI write) the code from the log, and use the closest sample below as a reference.

| Purpose | Procedure | Shows |
|---|---|---|
| **Start here** | `Main09` | Manual Discovery Log recorder (user actions, popups, iframe DOM changes, dialogs) |
| **Basics** | `Main01` | Reading a list and a table inside Shadow DOM and an iframe (`FindDeepElements`) |
| | `Main05` | Choosing which actions need a post-action wait |
| **Pages and windows** | `Main02` | Lazy-load scrolling with a best-effort quiescence wait |
| | `Main04` | Waiting for a manual login by URL and post-navigation activity |
| | `Main06` | Acting inside an iframe by context ID, without frame switching |
| | `Main13` | Capturing a new tab or window and choosing the main context |
| **Files** | `Main11` | File selection through a short-lived `input[type=file]` |
| | `Main12` | Correlated multiple downloads with a destination folder |
| **Waits and signals** | `Main03` | Two-stage route search, resource blocking vs. idle-ignore, Discovery Log |
| | `Main10` | `ArmContentSignal` for the settle-to-render gap |
| **Demanding live sites** | `Main07` | ServiceNow: consent auto-clicker, Shadow DOM click, network gate |
| | `Main08` | Google Flights: combined network, visibility, and stability gates |

**Installing a browser extension.** `ExecuteWebExtensionInstall` installs an unpacked extension at runtime with `webExtension.install`. The sample needs an extension already present in your everyday Chrome profile, so it is kept in a separate module, `src/BiDi_Sample_WebExtension.bas`, and is not part of the workbook. Import it to try it.
