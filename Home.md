# 1 Implementation Procedure for SeleniumVBA (ver.7.2 or later)

(1) To enable WebSocket communication from VBA, please import the one standard module starting with "BiDi_" and the two class modules starting with "BiDi" into the SeleniumVBA file you wish to use.

<img width="481" height="387" alt="WebDrive# 1 Implementation Procedure for SeleniumVBA (ver.7.2 or later)

(1) To enable WebSocket communication from VBA, please import the one standard module starting with "BiDi_" and the two class modules starting with "BiDi" into the SeleniumVBA file you wish to use.

<img width="481" height="387" alt="WebDriver BiDi" src="https://github.com/user-attachments/assets/98dc532f-9e1a-4607-8dd3-856db6288404" />

(2) Add the following description to the main routine of your standard module. That is all. Introduction has become significantly easier from ver. 7.2.

```vb:VBA
Dim driver As WebDriver: Set driver = New WebDriver
With driver
    
  ' Start
  .StartChrome
    
  ' Browser startup settings (for both Chrome and Edge)
  Dim caps As WebCapabilities: Set caps = .CreateCapabilities
  caps.EnableBiDiMode ' WebDriver BiDi becomes enabled
     
  ' Open
  .OpenBrowser caps

  ' Perform WebSocket communication to use WebDriver BiDi
  Dim bidi As New BiDiCommandWrapper
  bidi.ConnectTo .GetWebSocketUrl

  ' Typing "bidi." will display BiDi-specific methods
  bidi.
```

(3) Set the VBE error trapping to "Break on Unhandled Errors."

<img width="752" height="504" alt="WebDriver BiDi" src="https://github.com/user-attachments/assets/3cde0140-35fa-42eb-a227-24d64588439f" />

# 2 Getting Started: Build an Automation Module from a Manual Recording

Operate the target site by hand in the browser, and you have what an AI needs to write the code: the Discovery Log. In most cases you do not need to look up XPaths yourself.

## (1) Preparation

Once the setup in section 1 is done, you are ready. The published `SeleniumVBA_BiDi.xlsm` is already set up.
Use `Main09` in the standard module `BiDi_Sample`. In the VBE, place the cursor inside `Main09` and press F5.

## (2) Record

1. When `Main09` starts, an input box asks for the URL of the page to record (default: `https://note.com/`).
2. The page opens, and a separate tab with a **STOP RECORDING** button appears. The recorded tab then comes back to the front.
3. Wait until the page has finished loading, then perform the actions you want to automate by hand. Right after moving to another page, buttons and input fields can appear a moment later even when the page looks loaded; wait until the element you want is on screen before operating it. After each action, wait until the page has settled before starting the next one. Each action's requests and screen changes then form a separate block in the log, and the AI can tell the actions apart.
4. When you have finished, switch to the STOP tab and click the button (closing the tab with × also ends the recording). If you do neither, the recording ends 300 seconds after the STOP tab opened.
5. `discovery_log.txt` is saved in the same folder as the workbook.

> **After typing last:** A text field reports its value when it loses focus. If the last input is missing from the log, press Tab before clicking STOP.
> **Popups and new tabs:** Actions in a popup or a new tab opened by the recorded page are recorded too. Wait for a popup to settle before operating it, as with any page.  
> **Dialogs:** `alert`, `confirm`, and `prompt` dialogs stay open until you answer them (`Main09` creates the session with `svbaIgnore`). The log records the dialog type and whether you chose OK or Cancel; for `prompt` it keeps only the length of what you typed, so tell the AI the text.  
> **Not recorded:** drag-and-drop drops, scrolling, hover, individual key presses (Enter, Tab, Esc), and typing inside rich-text (`contenteditable`) editors. Tell the AI about such steps yourself.

## (3) Give the log to an AI

Give the AI these three files:

* `discovery_log.txt`
* `BiDiCommandWrapper.cls`
* `BiDi_Sample.bas`

Here is an example request. Copy it as is and change only the last line.

```text
Create a new standalone standard module (.bas) that replays the actions recorded in discovery_log.txt.
Use BiDiCommandWrapper.cls and BiDi_Sample.bas as references, and follow these rules:
- Number each action you infer from the log and describe it in a comment (for example: ' [3] Type the origin and pick a suggestion)
- Immediately before each action whose completion matters, arm the completion signal identified in the log
- Build each XPath from that action's [USER-ACTION] line, using id, aria-label, role, name, placeholder, data-testid, or a label's text. Mark uncertain XPaths in a comment. If an action has no [USER-ACTION] line, use DOM paths in the log as clues
- Do not match href or src from a [USER-ACTION] line exactly (use an ancestor id, the visible text, or a distinctive part of the path)
- For each click followed by [DOWNLOAD-WILL-BEGIN], use ExecuteDownloads instead of ExecuteClick
- For actions in a context listed by [USER-ACTION-SCOPE] status=added, open that popup with ExecuteOpenNewContext and operate it with the returned context ID
- If the button that opens a popup is inside a frame, pass that frame's context ID as ownerContextId to ExecuteOpenNewContext
- Do not wait for network idle on a click that closes its own popup
- For each [USER-PROMPT-OPENED], follow the JS dialog rules at the end of the log's ANALYSIS REQUEST (create the session with svbaIgnore and arm the answer before the action)
- Record a Discovery Log for re-verification: call StartDiscoveryLog (without captureUserActions) before the first navigation, and save it with StopAndSaveDiscoveryLog ".\discovery_log_replay.txt" at the end, also when the run stops on an error. Put a constant at the top of the module to turn recording on or off
- Use only APIs and arguments that can be verified in the supplied source code
Text I typed: "Sapporo" in the origin field
```

`discovery_log.txt` contains its own ANALYSIS REQUEST, which asks the AI to review noise filtering (IGNORE / BLOCK), wait times, and early STABLE results, so the request above does not need to repeat them.

The log records only the length of typed text, so tell the AI what you typed in the request. When a value is missing from the log, the AI asks you for it; answer its questions.

A page sometimes clicks other elements by itself when you click once (for example, a page that starts several downloads from one click). Such clicks are recorded in the same form as the clicks you made. If you do not tell the AI which clicks were yours, the generated code may repeat the page's own clicks.

Continue the following steps in the same AI conversation.

## (4) Run

Import the module the AI created into the workbook (VBE: File → Import File), then press F5.

## (5) When it does not work

An `Element not found` error means an XPath did not find its element. A common cause is an XPath that matches a link's `href` exactly.

```VBA
' Example that is not found
bidi.ExecuteClick "//a[@href='https://example.jp/menu/']"
```

The `href` in the log has been resolved to an absolute URL by the browser and stripped of its query. It can differ from the value written in the page's HTML, so an exact match may fail. Using an ancestor's id from the same log line, such as `ancestor1=<li id="nav3">`, the XPath can be rewritten as follows.

```VBA
' Rewritten with the ancestor's id
bidi.ExecuteClick "//li[@id='nav3']//a"
```

If an element is found but the click has no effect, although the same click worked during the recording, the site may ignore JavaScript clicks. Recorded clicks are real mouse clicks, while `ExecuteClick` uses `element.click()` by default. Set `bidi.UseTrustedClick = True` before that click (see [ExecuteClick](#executeclickxpath-searchtimeoutms-waitnetworkidle--contextid)).

If typed text appears in the field but the page does not react (no search, no suggestions, and an armed response never arrives), first check the XPath and `contextId`. If they are right, the site may ignore JavaScript input. Set `bidi.UseNativeKeys = True` before that input (see *ExecuteInputValue* in section 3).

If `UseTrustedClick = True` or native key input raises `... is not available in context ...: this tab does not answer context-targeted commands`, the action runs in a tab that answers only through its window realm (see *Basic Rules* in section 3). Use the default JavaScript click or input there.

If a click stops for about 30 seconds and then fails with Err 604 while a JavaScript dialog stays open, the dialog's answer was not set. Check that the session is created with `caps.SetUnhandledPromptBehavior svbaIgnore` and that `bidi.ArmUserPromptAnswer` comes right before that click (see *JS dialogs* in section 2 of the API details).

If that still does not work, open the browser's DevTools (F12), show the intended element and two or three levels of its ancestors in the Elements panel, and give the AI a screenshot. The element to operate is often a parent of the visible text. If an attribute value is long or easy to misread, also paste that value or the element's outerHTML as text. Ask the AI to build the XPath from stable attributes and to make sure it matches the visible element, not a hidden duplicate.

## (6) Re-run with recording and refine

Run the module with recording enabled and give the new log (`discovery_log_replay.txt`) to the AI. The manual recording, `discovery_log.txt`, is kept. Have it check that the signals arrived (`[SPA-SIGNAL-HIT]`) and that no wait finished too early (`[SPA-CONSENSUS-SUSPECT]`), and ask it for fixes.

A successful wait does not mean the data is right. After important steps, also have the AI add checks of counts or text. Repeat until the workflow runs reliably.

## (7) Sites that require login

On sites with multi-factor authentication or similar checks, log in by hand and automate only the steps after it. `Main04` in the sample shows this pattern: `ExecuteIsUrlContains` waits until the URL changes to the logged-in page before continuing. No password needs to be kept in the code or the environment.

When asking the AI, say: "Start like Main04: let me log in by hand, and continue when the URL contains ___." `Main04` waits up to 30 seconds for the login, so lengthen the wait if needed.

## (8) Before sharing a log

The log keeps button and label text, the text of chosen options, and the URL entered at startup (`[NAV-TARGET]`, recorded as is, query included). Review the whole log for personal or internal information before giving it to an AI or publishing it.

# 3 Wrapper Functions

In this article, I will introduce particularly powerful and practical major APIs from the VBA class `BiDiCommandWrapper`, which fuses the WebDriver BiDi protocol and CDP (Chrome DevTools Protocol).

This page reflects the **v8.2** API and runtime behavior.

## 📐 Basic Rules

**Locators:** Every API that targets an element takes an **XPath**. To search inside Shadow DOM, add **`searchShadow:=True`** to the same method; there is no separate Shadow method family. `AddIdleIgnoreSelector` (and the equivalent `IgnoreSelectors` property) is the only entry point that takes a CSS selector: it does not target an element for an action, but filters DOM mutations out of SPA-idle detection.

**Multiple matches:** When an XPath matches several elements, `ExecuteClick`, `ExecuteInputValue`, `ExecuteSelectValue`, and the triggers of `ExecuteDownloads`, `ExecuteOpenNewContext`, and `ExecuteSetFileSelectionViaDialog` use the **first visible** match. With no visible match, the first match is used. Readers (`ExecuteGet*`, `ExecuteIsElementVisible`) and `ExecuteSetFiles` always use the first match in document order. Set `bidi.PreferVisibleMatch = False` to use the first match in document order everywhere.

**No element objects:** The wrapper does not keep element references. Each call resolves the element from its XPath at that moment, so no stale object is left behind after the page re-renders or navigates. Write XPaths on stable attributes (`id`, `data-*`, `aria-label`) rather than positions. SeleniumVBA's own `WebElement` remains available from the `WebDriver` object.

**Wait deadline:** `maxTimeoutMs` is the real upper limit of a wait. Every command the wait sends to the browser, including retries and recovery after a page navigation, is kept within the remaining time. A lost session is reported as `vbObjectError + 1030`, not as a timeout. `WaitForUrlStability` is outside this rule and keeps its own timing.

**How clicks are made:** By default, `ExecuteClick` clicks with JavaScript `element.click()`. Set `bidi.UseTrustedClick = True` only for sites that need native pointer clicks. File dialogs, new tab/window capture, and download triggers always use native pointer clicks, regardless of this setting. Likewise, `ExecuteInputValue` types with JavaScript by default; set `bidi.UseNativeKeys = True` only for sites that need native key input.

**Tabs that answer only through their window realm:** On some sites a tab opened from the page does not reply to commands addressed to the tab, while scripts sent to its window realm still run. The J-PlatPat detail view (Edge) behaves this way, whether it is opened by automation or by hand. The wrapper notices this on the first action in such a tab (about 2.5 s, once per page) and sends that tab's element lookups and scripts to its window realm, so element actions, readers, the SPA wait, and stale-element recovery work as in any other tab. Commands that can only be addressed to the tab itself are unavailable there: `UseTrustedClick = True`, native key input (`UseNativeKeys = True` or `useNativeKeys:=True`), and file selection raise an error at once, and native-click triggers (new tab/window capture, downloads), navigation, history traversal, and `ArmUserPromptAnswer` are not supported in that tab. The Discovery Log shows `[CONTEXT-ROUTE] route=realm` for such a tab. Other tabs, windows, and frames keep the normal route.

---

## 📋 Key API List

| Category | API Name | Overview (Detailed Version) |
| :--- | :--- | :--- |
| **Navigation** | `ExecuteNavigateAndGetStatus` | Navigates and, by default, returns the actual correlated HTTP status of the main document. Missing HTTP-status correlation or navigation failure is surfaced as an error; `requireHttpStatus:=False` performs navigation without status capture and returns an empty string. |
| | `ExecuteTraverseHistory` | Moves backward or forward through browsing history by a signed delta. After the BiDi command returns, the wrapper performs bounded URL/SPA synchronization without replaying an ambiguous state-changing traversal. |
| **Element Operation** | `ExecuteClick` | Scrolls into the display area, focuses, and clicks. It automatically waits for communication to stabilize after the action, enabling extremely stable operation. |
| | `ExecuteInputValue` | Performs guarded text input for modern controlled inputs. The default path inserts text character by character after focus/target validation; optional native WebDriver BiDi key actions are also available. |
| | `ExecuteSelectValue` | Operates both standard `<select>` elements and custom dropdowns exposing visible `role="option"` items. Standard selects support Value or display-text selection; custom options are resolved strictly by visible text. |
| | `ExecuteSetFileSelectionViaDialog` | Handles file-selection flows where clicking a visible trigger opens a native file chooser and the underlying `input[type=file]` may be short-lived. It captures `input.fileDialogOpened`, applies the selected file(s) with BiDi `input.setFiles`, and then performs SPA synchronization. A completion signal is strongly recommended once site-specific completion evidence is known; without one, the operation can run in ungated discovery mode so the Discovery Log can reveal suitable completion evidence. |
| | `ExecuteRegisterAutoClicker` | Uses WebDriver BiDi `script.addPreloadScript` to station a "silent observer" inside the browser. It clicks elements as soon as they appear without waiting for VBA communication. This is useful for high-speed SPA redirects or transient pop-ups, including pop-ups built inside Shadow DOM (`searchShadow:=True`). |
| **JS Dialogs** | `ArmUserPromptAnswer` | Sets the answer to the next `alert`, `confirm`, or `prompt` dialog (OK or Cancel, and the text for `prompt`) **before** the action that opens it. The session must be created with `svbaIgnore`. |
| | `WaitUserPromptAnswer` | Waits until the browser has accepted the armed answer and returns `True` when it has. |
| | `DisarmUserPromptAnswer` | Removes an armed answer that no dialog used. Call it after every armed action, also on the error path. |
| | `UserPromptAnswerState` / `UserPromptAnswerStatus` | The outcome of the last armed answer, as one word or as a detailed line for diagnostics. |
| | `ExecuteHandleUserPrompt` | Answers a dialog that is already open while no action is waiting on it. |
| **Download** | `ExecuteDownloads` | Executes one or more download triggers through a unified batch API. Each accepted `browsingContext.downloadWillBegin` is correlated with its matching `browsingContext.downloadEnd`; single and multiple downloads use the same result structure, and ambiguous trigger outcomes are not replayed. |
| | `SetDownloadFolder` | Sets a global download destination for the current browser session through `browser.setDownloadBehavior`. The destination folder must already exist. |
| | `SetDownloadDenied` | Denies browser downloads through `browser.setDownloadBehavior`. A denied transaction remains observable through `ExecuteDownloads` with transaction status `canceled`; the enclosing batch reports `failed` when any accepted transaction is canceled. |
| | `ClearDownloadBehavior` | Clears the wrapper-owned global download behavior override and restores the browser/default download policy. Shutdown also performs best-effort cleanup when an override remains active. |
| **Information Retrieval** | `ExecuteGetText` | Returns normalized `textContent` from the first element matching the XPath. Consecutive whitespace is collapsed and leading/trailing whitespace is removed. |
| | `ExecuteGetAttribute` | Returns an element attribute. A missing attribute is returned as `Null`, while an existing empty attribute is returned as an empty string. |
| | `ExecuteGetProperty` | Returns a scalar DOM property such as `value`, `checked`, or `selectedIndex`. Strings, Booleans, numbers, and `Null` are supported. |
| | `ExecuteGetOuterHtml` | Returns the complete `outerHTML` of the first element matching the XPath, which is useful for diagnostics and structural inspection. |
| **Special/Hierarchical** | `GetIframeContextIdByUrl` | **Identifies iframe by URL.** By passing the obtained ID to other methods, you can operate directly inside the frame without using SwitchTo. |
| | `ExecuteFindWindowContextId` | Finds an already-created popup, new tab, or window by a partial URL or title and returns its `contextId`. It waits internally for the target context, so an external fixed delay is normally unnecessary. |
| | `ExecuteOpenNewContext` | Resolves and clicks one trigger exactly once, captures the newly created top-level browsing context through `browsingContext.contextCreated`, correlates it with the owner context, and returns detailed tab/window metadata. |
| | `SetMainContextId` | Explicitly pins a surviving top-level browsing context as the wrapper's main context. Child contexts and unknown context IDs are rejected. |
| | `GetMainContextId` | Returns the currently pinned main browsing context. If that pinned context has been destroyed, the wrapper reports the lost-main-context state rather than silently switching to another window. |
| | `ExecuteGetTitleByContextId` | Reads `document.title` from an explicitly specified browsing context without changing the wrapper's pinned main context. |
| | `ExecuteCloseContext` | Closes the specified browsing context. Closing the pinned main context also clears the wrapper's current main-context binding. |
| | `searchShadow:=True` | **A parameter, not a method.** Available on every API that takes an element XPath. The same XPath is searched in the document and in every nested ShadowRoot in one call; see the Shadow DOM section below. |
| | `ProbeShadowXPathSupport` | Checks on the current page whether the browser supports the XPath-based Shadow DOM search and returns the result as JSON. |
| **SPA Synchronization** | `ArmContentSignal` | Opens a one-shot completion gate when the subtree of an **existing element is rewritten**. This prevents the SPA wait from ending before delayed rendering begins. |
| | `ArmNetworkSignal` | Opens a one-shot completion gate when a matching API response arrives. This is useful when a specific response provides reliable evidence that an operation has completed. Responses that arrived before the arm and OPTIONS responses do not count; `requestMethod` can restrict the method. |
| | `ArmVisibilitySignal` | Opens a one-shot completion gate when a new or hidden element becomes visible. This is useful for result panels, dialogs, and dynamically inserted controls. |
| **Management/Optimization** | `AddIdleIgnoreSelector` | Excludes DOM mutations inside elements matching a CSS selector from SPA-idle detection. This is useful for clocks, animations, and other continuously updated regions that are unrelated to operation completion. |
| | `AddIdleIgnoreNetworkPattern` | Excludes matching network requests from SPA-idle detection. Because the requests are not blocked, telemetry and high-frequency background traffic can be ignored without changing page behavior. |
| | `ExecuteEnableResourceBlocking` | Blocks the loading of images, ads, etc. Minimizes network load and dramatically improves execution speed. |
| | `ExecuteWebExtensionInstall` | **Installs a browser extension dynamically** through WebDriver BiDi `webExtension.install`, with protocol-response validation. |
| | `AllowUiPump` | Controls guarded Office `DoEvents` during connection and command-correlation waits. Default: `False`. Set to `True` only when UI responsiveness is required during long synchronous waits and VBA re-entry is acceptable. |
| | `PreferVisibleMatch` | When an XPath matches several elements, actions use the first visible match (Default: `True`). Set `False` to use the first match in document order. |
| | `UseTrustedClick` | `False` (default): clicks with JavaScript `element.click()`. `True`: clicks with a native pointer click (`isTrusted=true`) after checking that the target is topmost at its center, and falls back to `element.click()` when it is covered. A target with no layout box yet is re-tested until it has one, within `maxTimeoutMs`. Enable only for sites that reject JavaScript clicks. |
| | `UseNativeKeys` | `False` (default): `ExecuteInputValue` types with JavaScript. `True`: later `ExecuteInputValue` calls that omit `useNativeKeys` use native key input. Enable only for sites that ignore JavaScript input. |
| **AI Collaboration** | `StartDiscoveryLog` | Records browser communication, errors, DOM changes, and SPA signal activity in detail. Outputs "AI-Ready" logs that LLMs such as Gemini or ChatGPT can use to diagnose causes and propose suitable wait conditions. |
| | `StopAndSaveDiscoveryLog` | Drains queued events, stops Discovery Log recording, and saves the result as a UTF-8 file without a BOM. The specified output file is overwritten if it already exists. |
| | `OpenDiscoveryStopTab` | Opens a **STOP RECORDING** button in a tab separate from the recorded page, to end a manual recording. |
| | `CloseDiscoveryStopTab` | Closes the STOP tab opened by `OpenDiscoveryStopTab`. |
| | `DiscoveryStopRequested` | `True` when the last recording was ended from the STOP tab, by the button or by closing the tab. |

---

## 🛠 Detailed Explanation of Each Major API

### 1. Navigation

#### ExecuteNavigateAndGetStatus(targetUrl, [waitNetworkIdle], [minStableMs], [maxTimeoutMs], [contextId], [requireHttpStatus])

Navigates to the specified URL. With `requireHttpStatus:=True` (Default), the wrapper temporarily observes `network.responseStarted`, correlates it with the navigation, and returns the **actual HTTP status of the main document as a String**. HTTP responses such as `"404"` are returned normally; navigation failures and cases where a real correlated HTTP status cannot be obtained raise an error instead of fabricating `"500"`.

When `waitNetworkIdle:=True`, the wrapper also performs its bounded SPA synchronization after the navigation. When `requireHttpStatus:=False`, HTTP-status capture is skipped; the navigation and optional settlement still run, and the method returns an empty string.

* **targetUrl** (String): Destination URL.
* **waitNetworkIdle** (Boolean): Whether to perform post-navigation SPA synchronization (Default: True).
* **minStableMs** (Long): Required quiet period after network and DOM activity stop (Default: 500 ms).
* **maxTimeoutMs** (Long): Maximum time allowed for the post-navigation synchronization (Default: 10000 ms; sanitized up to 600000 ms).
* **contextId** (String): Optional target tab or frame context.
* **requireHttpStatus** (Boolean): Whether a real correlated main-document HTTP status is required (Default: True). If False, the method returns `""`.

```VBA
Dim status As String

status = bidi.ExecuteNavigateAndGetStatus("https://example.com/dashboard")

If status = "200" Then
    Debug.Print "Navigation and SPA rendering successful"
Else
    Debug.Print "HTTP status: " & status
End If
```

> The post-navigation synchronization is the same SPA-idle wait used after actions, so it consumes a signal armed with `ArmNetworkSignal` before the call (see [Arming before navigation](#arming-before-navigation)). A post-navigation wait that ends in TIMEOUT does not raise an error; the method still returns the HTTP status. Check the Discovery Log (`[SPA-WAIT-END]`) when the wait result matters.

> While a Discovery Log is recording, this method writes `[NAV-TARGET] url=<targetUrl>` before navigating. The URL is logged exactly as given, query values and fragment included, so code generated from the log can open the same page. The line is not redacted; review it before sharing the log.

> This method returns the real correlated main-document HTTP status. It does not synthesize `"200"` / `"500"` results: protocol or navigation failures are raised as errors, while an actual HTTP error response such as `404` is returned as its real status.

#### ExecuteTraverseHistory(delta, [waitNetworkIdle], [minStableMs], [maxTimeoutMs], [contextId])

Moves backward or forward through the current browsing context's session history by calling the WebDriver BiDi `browsingContext.traverseHistory` command.

* **delta** (Long): Number of history entries to move. Use a negative value to go back and a positive value to go forward. `0` is invalid.
* **waitNetworkIdle** (Boolean): Whether to perform SPA synchronization after the traversal (Default: True).
* **minStableMs** (Long): Required quiet period after network and DOM activity stop.
* **maxTimeoutMs** (Long): Maximum time allowed for the post-traversal synchronization.
* **contextId** (String): Optional target tab or frame context.

```VBA
' Move back one history entry
bidi.ExecuteTraverseHistory -1

' Move forward one history entry
bidi.ExecuteTraverseHistory 1
```

The BiDi specification allows `browsingContext.traverseHistory` to return before the destination is fully restored. For this reason, the wrapper follows the command with bounded URL and SPA synchronization.

History traversal is state-changing. If a transport timeout, disconnection, or context-loss error makes the result ambiguous, the wrapper does **not** resend the command, recover it against another context, or retarget it to the current main context. This prevents an unintended second Back or Forward operation. When the restored page has a known completion condition, verifying a destination-specific element is still recommended.

### 2. Element Operation (Modern Framework Support)

> **Common trailing parameters:** Every method in this section and in sections 3 to 6 that takes an element XPath also accepts **`[searchShadow]`** (Default: False) as a trailing parameter, and all of them except `ExecuteUnregisterAutoClicker` and `GetAutoClickerScriptId` also accept **`[requireUnlocker]`** (Default: False). With `searchShadow:=True`, the XPath may also be an `Array` scope chain. They are omitted from the signatures in sections 2, 3, 5, and 6 for brevity; see "Shadow DOM Support" in section 5.

#### ExecuteClick(xpath, [searchTimeoutMs], [waitNetworkIdle], ..., [contextId])

Ensures execution in the order of "Auto-scroll to view" → "Focus" → "Click". Because it automatically performs synchronous waiting until any asynchronous communication triggered by the operation ends, extremely stable continuous operation is possible.

* **xpath** (String): XPath to identify the target element.
* **searchTimeoutMs** (Long): Maximum wait time for the element to appear (milliseconds).
* **waitNetworkIdle** (Boolean): Whether to wait for communication updates after clicking.

```VBA
' Reliable click including scroll and communication wait
bidi.ExecuteClick "//button[@id='submit-order']"

' The same click on a button inside Shadow DOM
bidi.ExecuteClick "//button[@id='submit-order']", searchShadow:=True
```

**How the click is delivered.** By default the wrapper clicks the element itself with JavaScript `element.click()`. With `bidi.UseTrustedClick = True`, it checks that the element is topmost at its center and sends a native pointer click (`pointerdown`, `mousedown`, `click`, all `isTrusted=true`), as a person would. If another element covers the target, such as a suggestion list or a banner, it clicks the element itself with `element.click()` instead and records the reason in the Discovery Log as `[TRUSTED-HITTEST]`. If the target has no layout box yet (for example a control in an iframe that is still off-screen), the check scrolls it into view and is repeated until the target has a box, within the action's `maxTimeoutMs`; the Discovery Log records this as `[TRUSTED-HITTEST-WAIT]`. The setting applies to `ExecuteClick` and the dropdown clicks of `ExecuteSelectValue`. `ExecuteRegisterAutoClicker` always clicks with JavaScript.

Use native pointer clicks only for sites that ignore JavaScript clicks, for example a control that reacts to `pointerdown`/`mousedown` or rejects untrusted events. The *Click* page of UI Testing Playground is one: its button changes color only with `UseTrustedClick = True`. Clicks in a manual recording are always real mouse clicks, so a click that worked while recording but does nothing on replay points to this setting. They can also break a site: on Google Flights they made the search results fail. Whether a site breaks cannot be detected in advance; run the scenario with `True` and `False` and compare the results and the Discovery Log.

```VBA
' Native pointer clicks (opt-in)
bidi.UseTrustedClick = True
bidi.ExecuteClick "//button[@aria-label='Search']"
```

**When the XPath matches several elements.** Modern sites often keep hidden copies of dialogs and menus, so a simple XPath can match an invisible element first. Actions use the first visible match, so the XPath does not need positional indexes or `aria-hidden` filters.

```VBA
' Matches a hidden 0x0 "Done" button and the visible one; the visible one is clicked
bidi.ExecuteClick "//button[contains(., 'Done')]"
```

#### ExecuteInputValue(xpath, valueToSet, [searchTimeoutMs], [waitNetworkIdle], [minStableMs], [maxTimeoutMs], [contextId], [useKeyEvents], [useNativeKeys], [selectAllFirst])

Inputs text while protecting against stale or replaced input targets. The default `useKeyEvents:=True` path focuses the control and inserts the requested text character by character, allowing controlled inputs to observe progressive changes instead of relying on a single `.value` overwrite.

If `useNativeKeys:=True`, the method uses WebDriver BiDi `input.performActions` for native key input. If `useKeyEvents:=False`, it uses the historical JavaScript `execCommand`/fallback input path. `useNativeKeys` takes precedence when both options are specified.

`bidi.UseNativeKeys = True` makes native key input the default for later calls that omit `useNativeKeys`. An explicit `useNativeKeys` argument still decides, and so does `useKeyEvents:=False` when `useNativeKeys` is omitted. The VBE shows the parameter as `UseNativeKeys`, the same name as the property; VBA names are not case-sensitive, so `useNativeKeys:=True` works as before.

Before typing, the default and `useKeyEvents:=False` paths wait until the focused element is a text field: a `<textarea>`, or an `<input>` whose type is `text`, `search`, `url`, or `tel` or that has no type. On other input types the wait runs to its 3-second limit, and `useKeyEvents:=False` then falls back to the default path, which the Discovery Log records as `[INPUT-BULK-FALLBACK]`.

`selectAllFirst:=True` (Default: False) prepends a native `Ctrl+A` chord before the requested keys, so the existing value is replaced by a real keyboard gesture. It applies only to native key input; the other input paths ignore it.

```VBA
' Default guarded character-by-character input
bidi.ExecuteInputValue "//input[@id='username']", "vba_user"

' Optional native WebDriver BiDi key actions
bidi.ExecuteInputValue _
    "//input[@id='username']", _
    "vba_user", _
    useNativeKeys:=True

' Native key input for every later call that omits useNativeKeys
bidi.UseNativeKeys = True
bidi.ExecuteInputValue "//input[@id='username']", "vba_user"
bidi.UseNativeKeys = False

' Native key input that first selects the existing value (Ctrl+A)
bidi.ExecuteInputValue _
    "//input[@id='username']", _
    "vba_user", _
    useNativeKeys:=True, _
    selectAllFirst:=True
```

#### ExecuteSelectValue(xpath, valueOrText, [selectByText], [searchTimeoutMs], [waitNetworkIdle], [maxTimeoutMs], [contextId])

Operates both standard HTML `<select>` elements and custom dropdown controls.

For a standard `<select>`, the method can select by internal Value or by displayed text and dispatches the required change/input events. For a non-`select` dropdown, it opens the control and resolves a **unique visible `role="option"`** whose normalized text exactly matches `valueOrText`; ambiguous visible matches are rejected instead of guessed.

```VBA
' Standard <select>: select by displayed text
bidi.ExecuteSelectValue _
    "//select[@name='calselect']", _
    "2026年03月", _
    True

' Custom dropdown: open the control and choose a unique visible role=option
bidi.ExecuteSelectValue _
    "//*[@id='country-dropdown']", _
    "Japan"
```

#### ExecuteSetFileSelectionViaDialog(triggerXPath, filePaths, [searchTimeoutMs], [fileDialogTimeoutMs], [minStableMs], [maxTimeoutMs], [contextId])

Handles file-selection flows where the HTML `input[type=file]` is created only after the user-facing attachment button is clicked and may exist only for a very short time. Instead of requiring VBA to locate that transient input directly, this method follows the browser's file-dialog flow.

Internally, the operation proceeds as follows:

1. Resolves `triggerXPath` and clicks the trigger using a trusted WebDriver BiDi pointer action. If the trigger is not topmost at its center (for example, covered by a banner), the method raises `TrustedClickRequired` instead of clicking.
2. Suppresses the Chromium native file chooser with the narrowly scoped CDP command `Page.setInterceptFileChooserDialog(enabled=true, cancel=false)`.
3. Observes the WebDriver BiDi `input.fileDialogOpened` event.
4. Obtains `event.element.sharedId` from the event and applies the file path(s) using BiDi `input.setFiles`.
5. Releases the native-picker interception and performs the final SPA synchronization.

> **Important:** The name **FileSelection** is intentional. `input.setFiles` changes the selected files of the HTML file input; it does **not** by itself mean that the web application's upload or subsequent processing has completed.
>
> Once a reliable application-level completion condition is known, arming `ArmNetworkSignal`, `ArmContentSignal`, and/or `ArmVisibilitySignal` is strongly recommended. However, an arm is deliberately **not required** before calling this method.
>
> With no active completion signal, the method performs an ungated idle-only synchronization. When Discovery Log recording is enabled, this first run acts as a discovery pass: its DOM and network activity can be used to identify a suitable completion signal for the next run. This follows the project's log-driven **observe → arm → re-measure** tuning cycle.

* **triggerXPath** (String): XPath of the visible button or element that opens the file chooser.
* **filePaths** (Variant): File path or file paths to select. When multiple files are supplied, the target file input must support multiple selection.
* **searchTimeoutMs** (Long): Maximum time to find the trigger element (Default: 10000 ms).
* **fileDialogTimeoutMs** (Long): Maximum time to wait for `input.fileDialogOpened` after the trigger is clicked (Default: 10000 ms).
* **minStableMs** (Long): Required quiet period after the armed completion signal(s) have been satisfied.
* **maxTimeoutMs** (Long): Maximum time allowed for the final SPA synchronization.
* **contextId** (String): Optional target tab, popup, or iframe context. The completion signal must be armed for the same context.

```VBA
Dim attachPath As String
attachPath = "C:\temp\report.pdf"

' Optional but recommended once the site's completion evidence is known.
' Replace the URL pattern with one appropriate for the target site.
bidi.ArmNetworkSignal "/api/upload"

' Click the attachment button, capture the file-dialog event,
' select the file, and then perform SPA synchronization.
bidi.ExecuteSetFileSelectionViaDialog _
    "//button[@id='attach-file']", _
    attachPath
```

When the correct completion condition is not yet known, the method can also be run without an arm while Discovery Log recording is enabled:

```VBA
bidi.StartDiscoveryLog

bidi.ExecuteSetFileSelectionViaDialog _
    "//button[@id='attach-file']", _
    attachPath

bidi.StopAndSaveDiscoveryLog "C:\temp\discovery_log.txt"
```

Inspect the resulting DOM and network activity, choose a concrete completion signal, arm it, and then run the same operation again. An ungated `STABLE` result is diagnostic rather than proof that application-level processing completed, because both "the application finished" and "the application ignored the change" can end in a quiet state.

Use `ExecuteSetFiles` when the `input[type=file]` itself can be located reliably. Use `ExecuteSetFileSelectionViaDialog` when the normal user flow begins by clicking a visible attachment control and the actual file input is transient or otherwise difficult to address directly.

The trigger click and `input.setFiles` are state-changing operations and are not blindly replayed after an ambiguous result. If file selection succeeds but the final completion wait fails, the raised error indicates that application work may already have started, so the entire file-selection operation should not simply be retried.

#### ExecuteRegisterAutoClicker(xpath, [timeoutMs], [searchShadow], [requireUnlocker])

Registers a persistent JavaScript-based `MutationObserver` through WebDriver BiDi `script.addPreloadScript`. The script is installed for newly created documents and frames before ordinary VBA-side element lookup begins, allowing transient controls to be handled without waiting for an additional VBA round-trip.

```VBA
' Example: Handle a "Save Successful" popup that might appear after any action
bidi.ExecuteRegisterAutoClicker "//button[text()='Dismiss']"

' Proceed with standard automation without worrying about the popup timing
bidi.ExecuteClick "//input[@id='save-records']"
```

With `searchShadow:=True`, the AutoClicker also finds the target inside Shadow DOM, which is common for consent banners and pop-ups built as web components. In this mode it observes every open ShadowRoot and additionally checks every 100 ms until `timeoutMs`, so ShadowRoots attached after the page has loaded are also covered. This repeated walk through every ShadowRoot is the cost of the mode, so use it only when the target is actually inside Shadow DOM.

```VBA
' Consent button inside a web component
bidi.ExecuteRegisterAutoClicker "//button[normalize-space()='Accept']", searchShadow:=True
```

A Shadow registration is a separate registration from a normal one, even for the same XPath. Pass the same `searchShadow` value to `ExecuteUnregisterAutoClicker` and `GetAutoClickerScriptId`.

#### JS dialogs: ArmUserPromptAnswer(accept, [userText], [contextId])

A click that opens `alert`, `confirm`, or `prompt` does not return while the dialog is open, so an answer cannot be sent after the click. Set the answer first; the wrapper answers the dialog as soon as it opens, from inside the click's wait.

The session must be created with `unhandledPromptBehavior` set to ignore. With the default setting, the browser closes the dialog itself (as Cancel) before VBA can answer it.

```VBA
Set caps = driver.CreateCapabilities
caps.SetUnhandledPromptBehavior svbaIgnore      ' before OpenBrowser
caps.EnableBiDiMode
driver.OpenBrowser caps
' ...
bidi.ArmUserPromptAnswer True                  ' OK (False = Cancel)
bidi.ExecuteClick "//button[@id='delete']"
If Not bidi.WaitUserPromptAnswer() Then Debug.Print bidi.UserPromptAnswerStatus
bidi.DisarmUserPromptAnswer                    ' also on the error path

bidi.ArmUserPromptAnswer True, "abc"           ' prompt(): enter abc and click OK
bidi.ExecuteClick "//button[@id='rename']"
If Not bidi.WaitUserPromptAnswer() Then Debug.Print bidi.UserPromptAnswerStatus
bidi.DisarmUserPromptAnswer
```

* **accept** (Boolean): `True` = OK, `False` = Cancel.
* **userText** (String, optional): Text to enter in a `prompt` dialog. It is sent only to `prompt` and is cleared from memory once sent.
* **contextId** (String, optional): The tab whose dialog is answered (default: the current target tab). Dialogs from the frames that tab has when you arm are answered too. A dialog in another tab is left alone, and the arm stays.

One arm answers one dialog. It stays until a dialog uses it or `DisarmUserPromptAnswer` is called, so a dialog that the page opens a moment after the click (for example from a timer) is still answered; call `WaitUserPromptAnswer` before disarming in that case. An arm left behind would answer an unrelated dialog later, so disarm after every armed action, including the error path.

`WaitUserPromptAnswer([timeoutMs])` (default 10000 ms) keeps receiving until the browser acknowledges the answer and returns `True` only then. `UserPromptAnswerState` returns one word, and `UserPromptAnswerStatus` a detailed line:

| State | Meaning |
| :--- | :--- |
| `armed` | Waiting for a dialog. |
| `sent` | The answer was sent; the browser's reply has not arrived yet. |
| `answered` | The browser accepted the answer. |
| `protocol-error` | The browser rejected the answer; `UserPromptAnswerStatus` shows the error. |
| `auto-handled` | The session setting was not ignore, so the browser had already closed the dialog. Nothing was sent. |
| `disarmed` | Removed before any dialog used it. |
| `cleared` | The connection ended while armed. |
| `send-failed` / `hook-error` | The answer could not be sent. |

If no arm matches a dialog, the click waits until its command timeout (Err 604, about 30 seconds) and the dialog stays open. Close it with `ExecuteHandleUserPrompt accept, [userText], [contextId]`, which answers a dialog that is already open while no action is waiting on it.

The Discovery Log records each dialog as `[USER-PROMPT-OPENED]` and `[USER-PROMPT-CLOSED]`, each arm as `[USER-PROMPT-ARM]`, and an arm that no dialog used as `[USER-PROMPT-DISARM] unused=true`.

### 3. Download

#### ExecuteDownloads(triggerXpaths, [searchTimeoutMs], [timeoutMs], [contextId], [allowCrossContext])

Executes one or more browser-download triggers and observes the resulting transactions through WebDriver BiDi events.

The method accepts a single XPath String, a Variant array, or a `Collection` of non-empty XPath strings. Single and multiple downloads use the same execution path and return the same batch-shaped `Dictionary`.

Before any trigger is clicked, every XPath is resolved. The wrapper then arms one owner-context download batch and dispatches the resolved triggers sequentially through trusted clicks. A trigger covered by another element falls back to a JavaScript click, recorded as `[TRUSTED-HITTEST]` in the Discovery Log. It does not wait for each transfer to finish before dispatching the next trigger, so previously started downloads may remain active while later triggers are clicked.

```text
Resolve all trigger XPaths
    ↓
Arm one download batch
    ↓
Trusted click A
Trusted click B
Trusted click C
    ↓
Correlate downloadWillBegin events
    ↓
Wait for every accepted downloadEnd
    ↓
Return one batch result
```

The wrapper drains pending events between trigger clicks. If a click has an ambiguous or failed outcome, that trigger is not replayed and later triggers are not blindly dispatched.

* **triggerXpaths** (Variant): One XPath String, a Variant array, or a `Collection` of non-empty XPath strings.
* **searchTimeoutMs** (Long): Maximum time to locate each trigger element (Default: 10000 ms).
* **timeoutMs** (Long): Maximum time for the batch-start stage and, separately, for the batch-completion stage (Default: 30000 ms).
* **contextId** (String): Optional owner tab, popup, or iframe browsing context.

```VBA
Dim result As Dictionary

' Single download
Set result = bidi.ExecuteDownloads( _
                 "//button[@id='download-report']", _
                 searchTimeoutMs:=5000, _
                 timeoutMs:=30000)
```

```VBA
Dim result As Dictionary

' Multiple independent download triggers
Set result = bidi.ExecuteDownloads( _
                 Array( _
                     "//*[@id='download-a']", _
                     "//*[@id='download-b']", _
                     "//*[@id='download-c']"), _
                 searchTimeoutMs:=5000, _
                 timeoutMs:=30000)
```

With `searchShadow:=True`, the outer `Array` still means a list of triggers. To narrow one trigger with a scope chain, pass a nested `Array`:

```VBA
' One trigger inside Shadow DOM, narrowed by its host
Set result = bidi.ExecuteDownloads( _
                 Array(Array("//my-panel", "//a[@id='download-report']")), _
                 searchShadow:=True)
```

##### Batch result

The returned outer `Dictionary` contains:

| Key | Meaning |
| :--- | :--- |
| `status` | `complete` only when every accepted transaction reports `complete`; otherwise `failed` when one or more accepted transactions report `canceled`. |
| `expectedCount` | Number of normalized trigger XPaths supplied to the batch. |
| `dispatchCount` | Number of trusted trigger clicks actually dispatched. |
| `startedCount` | Number of accepted correlatable `downloadWillBegin` transactions. |
| `terminalCount` | Number of accepted transactions that reached `complete` or `canceled`. |
| `completeCount` | Number of accepted transactions that ended with `complete`. |
| `canceledCount` | Number of accepted transactions that ended with `canceled`. |
| `context` | Browsing context that owns the batch. |
| `asyncEventsDroppedSinceArm` | Number of relevant bounded-FIFO event drops observed since the batch was armed. |
| `downloads` | A nested `Dictionary` containing the accepted per-download transactions, keyed by correlation key. |

Each entry in `result("downloads")` contains transaction information such as:

| Key | Meaning |
| :--- | :--- |
| `correlationKey` | Internal key used to identify the accepted transaction. |
| `correlationMode` | Correlation mode used by the wrapper. |
| `context` | Browsing context associated with the transaction. |
| `downloadId` | Browser-provided download identifier when available. |
| `navigationId` | Navigation identifier used by the fallback correlation path when available. |
| `suggestedFilename` | Filename suggested when the download began. |
| `url` | Download URL reported by the browser. |
| `state` | Internal transaction state. |
| `startedSeen` | Whether the matching start event was accepted. |
| `endSeen` | Whether the matching terminal event was accepted. |
| `status` | Browser-reported terminal status, normally `complete` or `canceled`. |
| `filePath` | Browser-reported filepath from `downloadEnd`, when supplied by the browser. |

```VBA
Dim downloads As Dictionary
Dim tx As Dictionary
Dim key As Variant

Set downloads = result("downloads")

Debug.Print "Batch status: " & result("status")
Debug.Print "Complete: " & result("completeCount")
Debug.Print "Canceled: " & result("canceledCount")

For Each key In downloads.Keys
    Set tx = downloads(key)

    Debug.Print "File: " & tx("suggestedFilename")
    Debug.Print "Status: " & tx("status")
    Debug.Print "Correlation: " & tx("correlationMode")
    Debug.Print "Path: " & tx("filePath")
Next key
```

##### Download correlation

Each accepted `browsingContext.downloadWillBegin` is correlated with its matching `browsingContext.downloadEnd`.

The wrapper prefers the browser-provided download identifier when it is usable. If it is not available, correlation falls back to the owner browsing context plus navigation identifier.

```text
Preferred:
download ID

Fallback:
context + navigation
```

Events from another browsing context do not become transactions in the active batch.

This is important for Chromium-based browsers that may omit the `download` field while still providing a usable `navigation` identifier. `correlationMode` and the Discovery Log expose the path used for each transaction.

##### Batch waiting and terminal semantics

The wait has two bounded stages:

1. **Batch-start stage:** waits until the expected number of correlatable `downloadWillBegin` transactions has been accepted.
2. **Batch-completion stage:** waits until every accepted transaction has reached `complete` or `canceled`.

The same public `timeoutMs` value is used for both stages, and the completion timer starts when the expected start set has been accepted.

A browser-reported `canceled` status is a normal terminal transaction outcome. The wrapper does not infer why the browser canceled the download. If one or more accepted transactions are canceled, the outer batch returns `status="failed"` together with the individual transaction results.

##### Structural safety checks

Conditions that make the batch structurally unreliable raise an error instead of returning an ordinary failed result.

These include:

* **DownloadBatchStartTimeout:** fewer correlatable starts than expected were accepted within `timeoutMs`.
* **DownloadBatchCompletionTimeout:** not all accepted transactions reached `complete` or `canceled` within `timeoutMs`.
* **DownloadBatchCountMismatch:** more correlatable downloads started than the number of supplied triggers.
* **DownloadBatchFilenameCollision:** multiple transactions in the same batch reported the same non-empty `suggestedFilename`.
* Relevant asynchronous event loss after the batch was armed.
* Trigger-click or protocol failures that leave the side effect ambiguous.

The trigger clicks are not replayed after these failures.

A same-filename collision is treated as structural because multiple browser transactions can target the same destination path and overwrite an earlier artifact. Once such a collision is observed between trigger dispatches, remaining triggers are not dispatched.

##### Browser-reported filepath

`filePath` is browser-reported information. `ExecuteDownloads` does **not** treat it as proof that the file currently exists on disk, has a particular size or hash, or will never be renamed, overwritten, or removed by another process.

Perform a separate filesystem check when business logic requires those guarantees.

The returned `filePath` is the full path. In the Discovery Log, `[DOWNLOAD-END]` and `[DOWNLOAD-BATCH-END-MATCHED]` show only the file name, so a log can be shared without revealing local folders.

#### SetDownloadFolder(folderPath)

Sets the global browser download destination for the current browser session using WebDriver BiDi `browser.setDownloadBehavior`.

The folder must already exist. The wrapper resolves and validates the path at the public API boundary before applying the browser-side setting.

```VBA
Dim downloadFolder As String
Dim fso As New FileSystemObject

downloadFolder = driver.ResolvePath(".\downloads", False)
If Not fso.FolderExists(downloadFolder) Then fso.CreateFolder downloadFolder

bidi.SetDownloadFolder downloadFolder
```

The setting is browser-side state and can outlive a particular WebSocket wrapper connection if it is not cleared.

#### SetDownloadDenied

Globally denies downloads for the current browser session.

```VBA
bidi.SetDownloadDenied

Dim deniedResult As Dictionary
Set deniedResult = bidi.ExecuteDownloads( _
                         "//button[@id='download-report']")

Debug.Print deniedResult("status")          ' failed
Debug.Print deniedResult("canceledCount")   ' 1
```

The nested transaction reports browser terminal status `canceled`. The wrapper does not infer whether cancellation was caused by this setting, browser policy, user action, security software, or another reason.

#### ClearDownloadBehavior

Clears the wrapper-owned global download behavior override and restores the browser/default download policy.

```VBA
bidi.ClearDownloadBehavior
```

Because `browser.setDownloadBehavior` is browser-side state, explicitly clearing it is recommended when the override is no longer needed. `BiDiCommandWrapper.Shutdown` also performs a best-effort clear before disconnecting when this wrapper has changed the download behavior.

These convenience methods expose the validated global download behavior. More narrowly scoped `userContexts` behavior is not exposed.


### 4. Information Retrieval

The following read-only methods locate the first element matching the XPath and return information from that element. They do not trigger post-action SPA synchronization because they do not change browser state. They always use the first match in document order; `PreferVisibleMatch` does not apply to them.

All four methods accept:

* **xpath** (String): XPath used to identify the first matching element.
* **searchTimeoutMs** (Long): Maximum time to wait for the element (Default: 10000 ms). Specify `0` for a single immediate lookup.
* **contextId** (String): Optional target tab or iframe context.
* **searchShadow** (Boolean): Also search inside Shadow DOM (Default: False).
* **requireUnlocker** (Boolean): With `searchShadow:=True`, fail immediately when the Global Shadow DOM Unlocker is not registered (Default: False).

If the target element is not found within the search timeout, an error is raised instead of returning an ambiguous empty value.

#### ExecuteGetText(xpath, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns normalized `textContent` from the element. Consecutive spaces, line breaks, tabs, and non-breaking spaces are collapsed into a single space, and leading/trailing whitespace is removed.

An existing element with no text returns an empty string.

```VBA
Dim providerName As String

providerName = bidi.ExecuteGetText( _
    "//h2[@class='provider-name']")

Debug.Print providerName
```

#### ExecuteGetAttribute(xpath, attributeName, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns the result of the DOM method `getAttribute(attributeName)`.

The return type is `Variant` so that the method can distinguish between:

* `Null`: The attribute does not exist.
* `""`: The attribute exists but its value is empty.
* A string value: The attribute exists and contains that value.

```VBA
Dim hrefValue As Variant

hrefValue = bidi.ExecuteGetAttribute( _
    "//a[@id='provider-details']", _
    "href")

If IsNull(hrefValue) Then
    Debug.Print "The href attribute does not exist."
Else
    Debug.Print CStr(hrefValue)
End If
```

Because this method reads the HTML attribute, values such as `href` may remain relative. Use `ExecuteGetProperty` when the resolved DOM property is required.

#### ExecuteGetProperty(xpath, propertyName, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns a scalar DOM property from the element. Supported result types are `String`, `Boolean`, numeric values, and `Null`.

This is useful for live state that may differ from the original HTML attribute, such as an input's current `value`, a checkbox's `checked` state, or a select element's `selectedIndex`.

```VBA
Dim currentValue As Variant
Dim isChecked As Variant

currentValue = bidi.ExecuteGetProperty( _
    "//input[@id='search-box']", _
    "value")

isChecked = bidi.ExecuteGetProperty( _
    "//input[@id='include-closed']", _
    "checked")
```

An undefined property, or a property whose value is an object or function, raises an error rather than returning an unsupported representation.

#### ExecuteGetOuterHtml(xpath, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns the complete `outerHTML` of the element, including the element's own start tag, attributes, descendants, and end tag.

```VBA
Dim cardHtml As String

cardHtml = bidi.ExecuteGetOuterHtml( _
    "//article[@data-provider-id='123']")

Debug.Print cardHtml
```

This method is useful for diagnostics, saving a structural snapshot, and examining dynamically generated markup.

### 5. Special/Hierarchical Operation (Shadow DOM, iframe & popup/window)

#### Shadow DOM Support

Shadow DOM is not handled by separate methods. Add **`searchShadow:=True`** to the ordinary method, and the same XPath is evaluated in the document and in every nested ShadowRoot, so you do not need to know how deeply the target is encapsulated. Operation, timeout, synchronization, context, and result semantics are exactly those of the ordinary method; only **element resolution** changes.

```VBA
' Without searchShadow: document only (default, unchanged behavior)
bidi.ExecuteClick "//*[@id='utility-sign-in']//button"

' With searchShadow: document and every nested ShadowRoot
bidi.ExecuteClick "//*[@id='utility-sign-in']//button", searchShadow:=True
```

The parameter is available on every API that takes an element XPath:

| Group | APIs |
| :--- | :--- |
| Element operation | `ExecuteClick`, `ExecuteInputValue`, `ExecuteElementAction`, `ExecuteSelectValue`, `ExecuteSetFiles`, `ExecuteSetFileSelectionViaDialog`, `ExecuteWizSelectDropdown` |
| Information retrieval | `ExecuteGetText`, `ExecuteGetAttribute`, `ExecuteGetProperty`, `ExecuteGetOuterHtml`, `ExecuteIsElementVisible` |
| Capture transactions | `ExecuteDownloads`, `ExecuteOpenNewContext` |
| AutoClicker | `ExecuteRegisterAutoClicker`, `ExecuteUnregisterAutoClicker`, `GetAutoClickerScriptId` |
| SPA synchronization | `ArmContentSignal`, `ArmVisibilitySignal` |

`ArmNetworkSignal` has no such parameter, because network-response matching is independent of DOM encapsulation.

> **Migrating from v6.3:** replace `ExecuteShadowClick xpath` with `ExecuteClick xpath, searchShadow:=True`, and likewise for the other `ExecuteShadow*` methods. `ExecuteShadowElementAction` becomes `ExecuteElementAction ..., searchShadow:=True`.

##### Why the default stays document-only

The default (`searchShadow:=False`) uses the standard WebDriver BiDi `browsingContext.locateNodes`. A Shadow search walks every ShadowRoot on the page while it is waiting for the element to appear, which costs more on heavy pages, and it may match an element inside a web component that you did not intend to target. Use `searchShadow:=True` only for targets that are actually inside Shadow DOM.

##### How the target is resolved

One `script.callFunction` walks the document and every ShadowRoot recursively. Inside each root, the browser's native XPath engine evaluates the XPath, so predicates such as `text()`, `normalize-space()`, `contains()`, and attribute tests behave exactly as they do in the normal DOM.

```VBA
' Deep search across Shadow DOM with a single XPath.
' No Shadow-host path is required when the target can be identified directly.
bidi.ExecuteClick "//*[@id='utility-sign-in']//button", searchShadow:=True

' Text predicates work inside each root as usual
bidi.ExecuteClick "//button[normalize-space()='Sign in']", searchShadow:=True
```

An array narrows the search in stages. Each XPath is deep-searched within the current scope; when the matched element has a ShadowRoot, the next XPath starts from that ShadowRoot, otherwise from the element itself. An array is accepted only with `searchShadow:=True`.

```VBA
bidi.ExecuteClick Array( _
    "//settings-ui", _
    "//settings-main", _
    "//*[@id='confirm-button']"), searchShadow:=True
```

Capture transactions (`ExecuteDownloads`, `ExecuteOpenNewContext`, `ExecuteSetFileSelectionViaDialog`) click their trigger with a native pointer action when it is topmost at its center; this also works inside Shadow DOM (verified on Edge). When the trigger is covered, `ExecuteOpenNewContext` and `ExecuteSetFileSelectionViaDialog` raise `TrustedClickRequired`, and `ExecuteDownloads` falls back to a JavaScript click.

##### Rules and known limits

* **One location path starting with `/`:** Expressions starting with `(` (for example `(//button)[2]`) and top-level unions (`|`) are rejected before the search starts. XPath syntax errors also fail immediately rather than being retried until the timeout. A CSS selector passed by mistake is rejected by the same check. These rules apply only with `searchShadow:=True`; without it, any XPath accepted by the browser can be used.
* **Search order:** Each root is searched before the roots nested inside it. Readers use the first match in this order; actions use the first visible match in this order, checked only at the last step of an array. When the same XPath matches in several roots, use an array to restrict the search to the intended host.
* **One tree per evaluation:** Each XPath is evaluated within a single tree. `ancestor::` stops at the ShadowRoot boundary, and string values (`.` and `text()`) do not include text assigned to the element through `<slot>`. When a label is slotted from the light DOM, match it on the host side instead.
* **Element nodes only:** An XPath that selects a text node (for example `//button/text()`) is reported as not found.
* **iframes are separate:** The search does not enter iframes. Obtain the frame's `contextId` with `GetIframeContextIdByUrl` and pass it together with `searchShadow:=True`.

##### Closed ShadowRoots and the Global Shadow DOM Unlocker

`ConnectTo` installs the **Global Shadow DOM Unlocker** on a best-effort basis. For ShadowRoots created after the unlocker is installed, calls to `attachShadow({mode:'closed'})` are exposed as open roots so that the Shadow search can reach them.

The unlocker applies only to documents created after `ConnectTo`. A ShadowRoot that was already created as closed before the unlocker became active cannot be retroactively opened; reload the page after connecting. Pass `requireUnlocker:=True` (together with `searchShadow:=True`) to make the call fail immediately when the unlocker is not registered.

The unlocker is browser-session-side state. During shutdown the wrapper removes or contains its preload registration and disables/restores the active hook on a best-effort basis so that a later connection does not inherit an uncontrolled old Shadow hook.

##### Checking browser support

`ProbeShadowXPathSupport` temporarily attaches a test host to the current page, checks how the browser evaluates XPath around a ShadowRoot, removes the host, and returns a JSON string. The approach requires `parentStepIntoShadowRoot` to be `"ok"`; this was verified on Edge 154.

```VBA
Debug.Print bidi.ProbeShadowXPathSupport()
```

> **In short:** use the normal DOM documentation for what an operation does, and use this section only for how its Shadow DOM target is resolved.

#### GetIframeContextIdByUrl(partialUrl, [timeoutMs])

Identifies an iframe by a part of its URL and obtains an operation ID (`contextId`). By passing this ID to the `contextId` argument of any other method, you can operate directly within that frame.

```VBA
Dim conID As String
conID = bidi.GetIframeContextIdByUrl("login_frame")

' Click an element inside the frame by specifying the ID
bidi.ExecuteClick "//button[@id='submit']", , , , , conID
```

#### ExecuteFindWindowContextId(matchType, matchValue, [timeoutMs], [waitForComplete])

Finds a popup, new tab, or separate top-level window and returns its `contextId`. The target can be identified by a partial URL or by a partial document title.

* **matchType** (`BiDiMatchBy`): Use `MatchByUrl` to search by URL or `MatchByTitle` to search by document title.
* **matchValue** (String): Substring expected in the target URL or title.
* **timeoutMs** (Long): Maximum time to search for the target context (Default: 5000 ms).
* **waitForComplete** (Boolean): When `True`, the method also waits until the target document reaches `document.readyState = "complete"` (Default: `True`).

The method repeatedly obtains the current browsing-context tree until a matching top-level context appears. Therefore, an external fixed delay such as `Sleep` is normally unnecessary before calling it.

```VBA
Dim popupContextId As String

' Open the popup from the current context
bidi.ExecuteClick "//button[@id='open-popup']"

' Obtain the popup Context ID by title
popupContextId = bidi.ExecuteFindWindowContextId( _
                        MatchByTitle, _
                        "Popup Test")

' Operate elements inside the popup
bidi.ExecuteInputValue _
        "//input[@id='popup-input']", _
        "popup-ok", _
        contextId:=popupContextId

bidi.ExecuteClick _
        "//button[@id='popup-button']", _
        contextId:=popupContextId

' Close only the popup
bidi.ExecuteCloseContext popupContextId
```

Use `MatchByUrl` instead of `MatchByTitle` when the popup is more reliably identified by its URL. For SPA popups, `document.readyState = "complete"` does not necessarily mean that all asynchronous rendering has finished, so a target-element or SPA-specific wait may still be required after obtaining the Context ID.

> **Print preview:** The print preview opened by `window.print()` (`edge://print/`) does not appear in the BiDi browsing-context tree, so this method cannot find it (observed on Edge 154, 2026-10-03). The preview is visible to classic WebDriver as a second window handle; operate the print dialog through classic SeleniumVBA.

#### ExecuteOpenNewContext(triggerXPath, [searchTimeoutMs], [timeoutMs], [ownerContextId])

Captures the **new top-level browsing context caused by one specific trigger click**. This is different from `ExecuteFindWindowContextId`, which searches the current context tree by URL or title after a popup or window already exists.

The operation is intentionally transaction-like:

1. Resolves `triggerXPath` before opening the capture boundary.
2. Snapshots the current top-level browsing contexts and records the owner context.
3. Arms observation for `browsingContext.contextCreated`.
4. Performs one trusted click on the trigger.
5. Accepts a newly created top-level context when it can be correlated with the owner.
6. Returns the captured context metadata without automatically changing the wrapper's pinned main context.

When `originalOpener` is present in the BiDi event, it must be the armed owner context or another frame in the owner's tab. The second case covers pages where a button in one frame opens the window through a script in a sibling frame (seen on the Japan Customs trade statistics search). The result's `openerScope` tells which case matched. A context opened by another tab is ignored. When `originalOpener` is unavailable, the wrapper falls back to a baseline-difference strategy and accepts only a top-level context that did not exist before the trigger.

```VBA
Dim opened As Dictionary
Dim newContextId As String

Set opened = bidi.ExecuteOpenNewContext( _
                 "//*[@id='open-window']", _
                 searchTimeoutMs:=5000, _
                 timeoutMs:=10000)

newContextId = CStr(opened("context"))

Debug.Print "Context: " & newContextId
Debug.Print "Kind: " & CStr(opened("kind"))
Debug.Print "Correlation: " & CStr(opened("correlation"))
Debug.Print "Original opener: " & CStr(opened("originalOpener"))
Debug.Print "Opener scope: " & CStr(opened("openerScope"))
```

* **triggerXPath** (String): XPath of the element that opens the new tab or window.
* **searchTimeoutMs** (Long): Maximum time to resolve the trigger element (Default: 10000 ms).
* **timeoutMs** (Long): Maximum time to capture the new top-level context after the trigger is clicked (Default: 10000 ms).
* **ownerContextId** (String): Optional context that owns the trigger. When omitted, the wrapper resolves the current target context. Pass the frame's context ID when the trigger is inside a frame.

The returned `Dictionary` contains:

| Key | Meaning |
| :--- | :--- |
| `context` | Captured top-level browsing context ID. |
| `url` | URL reported by the `contextCreated` event. |
| `originalOpener` | Browser-reported opener context ID, when available. |
| `clientWindow` | Browser-reported client-window ID of the captured context, when available. |
| `ownerContext` | Context ID that owned the trigger. |
| `ownerClientWindow` | Client-window ID of the owner, when available. |
| `correlation` | Correlation mode: `originalOpener` or `baseline-diff`. |
| `candidateCount` | Number of matching new top-level candidates observed for the single trigger. |
| `foreignIgnored` | Number of new contexts ignored because their opener was neither the owner nor another frame in the owner's tab. |
| `openerScope` | `owner` when the opener is the owner context, `same-tab` when it is another frame in the owner's tab, empty when `originalOpener` was not used. |
| `kind` | `tab`, `window`, or `unknown`. When both client-window IDs are available, equal IDs mean `tab`; different IDs mean `window`. |

The method follows an **exactly-one-trigger / exactly-one-new-context** contract. It does not replay the trigger after an ambiguous failure. If multiple matching top-level contexts appear, lifecycle events are lost after the arm boundary, or the captured context is destroyed before capture completes, the wrapper raises an error instead of guessing which context should be returned.

To operate the captured tab or window, pass `context` as `contextId` to element actions and readers. If that tab answers only through its window realm, the wrapper switches to it on the first action (see *Tabs that answer only through their window realm* in [Basic Rules](#-basic-rules)).

#### Main-context pinning: SetMainContextId / GetMainContextId

Opening or capturing another top-level context does **not** silently make it the wrapper's main context. Use `SetMainContextId` when subsequent calls that omit `contextId` should operate against a different top-level context.

```VBA
Dim originalContext As String
Dim opened As Dictionary
Dim newWindowContext As String

originalContext = bidi.GetMainContextId()

Set opened = bidi.ExecuteOpenNewContext( _
                 "//*[@id='open-window']")

newWindowContext = CStr(opened("context"))

' Operate explicitly without changing the main context.
Debug.Print bidi.ExecuteGetTitleByContextId(newWindowContext)

' Pin the new window only when that is intentionally desired.
bidi.SetMainContextId newWindowContext
Debug.Print "Pinned main: " & bidi.GetMainContextId()

' Restore the original owner before closing the new window.
bidi.SetMainContextId originalContext
bidi.ExecuteCloseContext newWindowContext
```

`SetMainContextId` validates the current browsing-context tree and accepts only an existing **top-level** context. An iframe/child context cannot be pinned as the main context.

The wrapper also tracks destruction of the pinned main context. If that context disappears, `GetMainContextId` reports the lost-main-context condition and requires an explicit `SetMainContextId` to a surviving top-level context rather than silently choosing another tab or window. This avoids accidental retargeting when multiple top-level contexts exist.

#### ExecuteGetTitleByContextId(contextId)

Returns the `document.title` of the explicitly specified browsing context. It is useful for inspecting a captured tab or window without changing the wrapper's main-context pin.

```VBA
Debug.Print bidi.ExecuteGetTitleByContextId(newContextId)
```

#### ExecuteCloseContext(contextId)

Closes the specified browsing context through `browsingContext.close`.

```VBA
bidi.ExecuteCloseContext newContextId
```

If the closed context is the currently pinned main context, the wrapper clears that binding. When other top-level contexts remain, explicitly select the intended survivor with `SetMainContextId`.

> **Choosing between the two window APIs:** Use `ExecuteFindWindowContextId` when you need to locate an existing top-level context by URL or title. Use `ExecuteOpenNewContext` when one known click is expected to create exactly one new tab or window and you want that creation to be correlated with the triggering context.

### 6. SPA Synchronization Signals

Ordinary SPA synchronization waits until network activity and DOM changes become quiet. However, some sites temporarily appear quiet before delayed rendering begins. This interval is called the **settle-to-render gap**.

The following three methods add explicit completion evidence to the next SPA synchronization wait.

| API | Completion Evidence | Trigger Type |
| :--- | :--- | :--- |
| `ArmContentSignal(xpath, [includeAttributes], [contextId], [searchShadow], [requireUnlocker])` | An existing element's subtree is rewritten | Edge |
| `ArmNetworkSignal(pattern, [contextId], [allowContextless], [requestMethod])` | A matching API response arrives | Event |
| `ArmVisibilitySignal(xpath, [contextId], [searchShadow], [requireUnlocker])` | A new or hidden element becomes visible | Level, latched |

When a signal is detected, the DOM-quiet timer is reset. The wrapper then observes a complete `minStableMs` quiet period after the signal. This prevents the wait from ending during the settle-to-render gap without requiring a larger fixed wait threshold.

Signals are one-shot. They are consumed when the next SPA-idle wait ends, regardless of whether the operation succeeds or times out. No separate signal timeout is added; the operation's existing `maxTimeoutMs` remains the single deadline.

#### ArmContentSignal(xpath, [includeAttributes], [contextId], [searchShadow], [requireUnlocker])

Monitors the subtree of an existing element and opens the completion gate when that subtree is rewritten. By default, child-list and character-data changes count; set `includeAttributes:=True` when attribute changes should also satisfy the signal. `contextId` can explicitly bind the signal to a tab or frame.

This is suitable for existing tables, lists, grids, or result containers whose contents are replaced after an operation.

```VBA
' Evidence: the existing table body is rewritten
bidi.ArmContentSignal "//*[@id='table-body']"

' The signal applies to this click's synchronization wait
bidi.ExecuteClick yearTabXPath
```

The target element must already exist when the signal is armed. A missing target or invalid XPath raises an error immediately instead of silently degrading to an ungated wait.

With `searchShadow:=True`, the target can be inside Shadow DOM, and rewrites inside ShadowRoots nested within the target (for example, rows rendered by web components) also count. One case is not detected: a ShadowRoot attached later to an element that is already inside the target, when nothing else changes in the observed area afterwards. Without `searchShadow`, rewrites inside such nested ShadowRoots are not observed.

```VBA
' Evidence: a results container inside Shadow DOM is rewritten
bidi.ArmContentSignal "//*[@id='result-list']", searchShadow:=True
bidi.ExecuteClick searchButtonXPath
```

#### ArmNetworkSignal(pattern, [contextId], [allowContextless], [requestMethod])

Opens the completion gate when a matching API response is received through the WebDriver BiDi `network.responseCompleted` event. `contextId` can explicitly bind the signal to the intended tab or frame.

A response that reached the wrapper before the arm does not count (`[SPA-SIGNAL-STALE-SKIP]`), even if it is processed later. OPTIONS responses (CORS preflights) do not count unless `requestMethod:="OPTIONS"` is given (`[SPA-SIGNAL-METHOD-SKIP]`). A response to a request started before the arm can still count when it completes after the arm, so a hit does not prove that the action caused the response.

The pattern uses the same notation as `AddIdleIgnoreNetworkPattern`. Matching is performed before Discovery Log or recorder filtering, so a filtered response can still be used as completion evidence.

```VBA
' Evidence: the API response responsible for loading the results has arrived
bidi.ArmNetworkSignal "rpcids=BVAT3"

bidi.ExecuteClick searchButtonXPath
```

This method is useful when a specific API response provides clearer completion evidence than general network-idle detection.

* **pattern** (String): URL pattern of the response to wait for. An empty pattern raises an error.
* **contextId** (String): Optional tab or frame context that owns the signal. Only responses whose browsing context matches it exactly can satisfy the signal; responses from other tabs or frames are rejected (`[SPA-SIGNAL-CTX-MISS]`).
* **allowContextless** (Boolean): Also accept matching responses that carry no browsing context, typically requests issued by a Web Worker (Default: False). Such a hit cannot be attributed to the owner tab, so the log marks it `ctx=(empty) | contextlessOptIn=true | attribution=unverified`. Enable it only when the Discovery Log shows the completion response with `ctx=(empty)`.
* **requestMethod** (String): Accept only responses to this HTTP method, for example `"POST"` (Default: any method except OPTIONS). The `[SPA-SIGNAL-HIT]` line shows `method=`.

```VBA
' Evidence: the results API, fetched by a Web Worker, has arrived
bidi.ArmNetworkSignal "/api/search", allowContextless:=True
bidi.ExecuteClick searchButtonXPath
```

##### Arming before navigation

`ArmNetworkSignal` can be armed before `ExecuteNavigateAndGetStatus`. The post-navigation wait consumes it like an action wait, so the navigation does not settle until the matching response has arrived. This is useful when the content API of a page arrives late, after the URL has become stable.

```VBA
' Evidence: the initial product list has been loaded
bidi.ArmNetworkSignal "api.practicesoftwaretesting.com/products"
bidi.ExecuteNavigateAndGetStatus "https://practicesoftwaretesting.com/"
```

The network signal is held on the VBA side and bound to the browsing-context ID, which survives navigation. `ArmContentSignal` and `ArmVisibilitySignal` cannot be used this way: their observers live in the page and are destroyed by navigation (`[SPA-SIGNAL-LOST]`).

Verified on the Practice Software Testing demo site with a negative control: a pattern that never occurs made the post-navigation wait end `TIMEOUT` with `signal=net:miss` at `maxTimeoutMs`, although the page had been quiet for several seconds. When the matching response arrives before `[SPA-WAIT-BEGIN]`, the gate is already open at the start and the wait behaves like an ungated wait; use the Discovery Log to decide whether a pre-navigation arm adds anything for the target page.

Because the post-navigation wait does not raise on TIMEOUT, a mistyped pattern costs the full `maxTimeoutMs` and the procedure then continues. Confirm `[SPA-SIGNAL-HIT]` in the Discovery Log when introducing a pre-navigation arm.

#### ArmVisibilitySignal(xpath, [contextId], [searchShadow], [requireUnlocker])

Opens the completion gate when an element matching the XPath becomes visible. `contextId` can explicitly bind the signal to the intended tab or frame.

This is suitable for result panels, completion messages, dialogs, buttons, and other controls that appear after an asynchronous operation.

```VBA
' Evidence: the results panel becomes visible
bidi.ArmVisibilitySignal "//*[@id='search-results']"

bidi.ExecuteClick searchButtonXPath
```

The target must not already be visible when the signal is armed. An already-visible target or invalid XPath raises an error immediately, preventing old page state from being treated as evidence for the next operation.

With `searchShadow:=True`, the target can be inside Shadow DOM. Until the target becomes visible, every check walks all ShadowRoots on the page, so use it only when the target is actually inside Shadow DOM.

#### Combining Multiple Signals

Multiple signal types can be armed together. They are combined with **AND semantics**, meaning that all armed signals must be detected before the SPA synchronization wait can complete.

```VBA
' Require both the API response and the resulting visible panel
bidi.ArmNetworkSignal "GetShoppingResults"
bidi.ArmVisibilitySignal "//*[@id='flight-results']"

bidi.ExecuteClick searchButtonXPath
```

This is useful when both server-side completion and browser-side rendering must be confirmed.

#### DisarmSignal

Clears all currently armed signals.

```VBA
bidi.DisarmSignal
```

#### Signal Diagnostics

Signal activity is recorded in the diagnostic timeline.

```text
[SPA-SIGNAL-ARM]
[SPA-SIGNAL-HIT]
[SPA-SIGNAL-ARM-FAIL]
[SPA-SIGNAL-STALE-SKIP]
[SPA-SIGNAL-METHOD-SKIP]
[SPA-SIGNAL-LOST]
[SPA-SIGNAL-DISARM]
```

`[SPA-SIGNAL-ARM]` names the target as `xpath=...`, or as `shadowXPath=[...]` for a Shadow arm.

The `[SPA-WAIT-BEGIN]` and `[SPA-WAIT-END]` lines also include signal status.

```text
signal=net:hit,dom:miss
```

The `quietAtHit=` value shows how much apparent quiet time was discarded when the signal reset the DOM-quiet timer. These records help determine whether the selected signal is appropriate for the target SPA operation.

### 7. Management, Debugging, & AI Collaboration

During SPA synchronization, continuously changing DOM regions or recurring background requests can prevent the page from being judged idle even after the main operation has completed.

The Ignore functions remove such noise from SPA-idle detection without stopping the underlying page activity.

* **Ignore**: The DOM mutation or network request still occurs, but it is excluded from SPA-idle detection.
* **Block**: The matching network request itself is stopped at the browser level.

When it is unclear whether a request is required by the page, Ignore is the safer first choice. Block should be used only for resources that have been confirmed unnecessary.

#### AddIdleIgnoreSelector(cssSelector)

Excludes DOM mutations inside elements matching the specified CSS selector from SPA-idle detection.

This is suitable for clocks, animations, carousels, live status displays, and other regions that continue to update independently of the operation being automated.

* **cssSelector** (String): CSS selector identifying a DOM region to exclude from SPA-idle monitoring.

```VBA
' Ignore a clock that updates continuously
bidi.AddIdleIgnoreSelector ".live-clock"

' Ignore an animation region unrelated to operation completion
bidi.AddIdleIgnoreSelector "#animation-container"
```

This setting does not stop DOM updates. The target region continues to change normally, but those mutations no longer reset the SPA quiet timer.

#### AddIdleIgnoreNetworkPattern(urlPattern)

Excludes network requests whose URLs contain the specified pattern from SPA-idle detection.

This is suitable for telemetry, analytics, periodic status checks, and other background traffic that is unrelated to completion of the current browser operation.

* **urlPattern** (String): URL substring to exclude from SPA-idle monitoring. The pattern is matched against the URL that page code passed to `fetch()` / `XMLHttpRequest.open()`, which is often relative for same-origin requests; omit the host in that case (for example `"/search?tbm=map"`). `*` can be used as a wildcard.

```VBA
' Ignore telemetry traffic during SPA synchronization
bidi.AddIdleIgnoreNetworkPattern "generate_204"
bidi.AddIdleIgnoreNetworkPattern "/log?"

' Ignore a periodic heartbeat endpoint
bidi.AddIdleIgnoreNetworkPattern "/heartbeat"
```

The matching request is not blocked. Communication between the browser and server continues normally, while only its effect on SPA-idle detection is removed.

`ArmNetworkSignal` matching occurs before the Ignore filter is applied. Therefore, the same response can be ignored during ordinary idle detection while still being used as explicit completion evidence for a specific operation.

```VBA
' Ignore this response during ordinary SPA-idle detection
bidi.AddIdleIgnoreNetworkPattern "GetShoppingResults"

' Use the same response as explicit completion evidence for the next operation
bidi.ArmNetworkSignal "GetShoppingResults"
bidi.ExecuteClick searchButtonXPath
```

#### ExecuteEnableResourceBlocking(patterns)

Blocks images, ads, tracking communications, etc., at the browser level. By eliminating unnecessary communication, execution speed is dramatically improved.

```VBA
' Accelerate by blocking images and ad domains
Dim blockList

blockList = Array( _
    "*.png", _
    "*.jpg", _
    "*google-analytics.com*", _
    "*doubleclick*" _
)

bidi.ExecuteEnableResourceBlocking blockList
```

#### ExecuteWebExtensionInstall(extensionPath)

Installs a Chrome extension from the specified path into the current browser session. This allows for dynamic integration of ad blockers, security enhancements, or specific business auxiliary tools within the automation process.

* **extensionPath** (String): The extension's version folder that directly contains `manifest.json`. The folder name changes when Chrome updates the extension; `Main01` picks the newest one automatically.

```VBA
' Current Chrome needs no extra startup flags (older builds may need
' --remote-debugging-pipe and --enable-unsafe-extension-debugging)

' Dynamically install a Chrome extension
bidi.ExecuteWebExtensionInstall _
    Environ("LOCALAPPDATA") & _
    "\Google\Chrome\User Data\Default\Extensions\" & _
    "aapbdbdomjkkjkaonfhkkikfgjllcleb\2.0.16_0"
```

#### AllowUiPump

Controls whether guarded Office `DoEvents` calls are allowed while the communicator is waiting for a connection or for a matching command response.

The default is `False`, preserving non-reentrant command-correlation behavior. With the default setting, a long synchronous command can leave Excel temporarily unresponsive while VBA owns the correlation wait. The browser-side operation timeout can be configured up to 600000 ms, and the communicator's command-correlation ceiling is 605000 ms (600 seconds plus a 5-second response margin).

Set `AllowUiPump = True` only when keeping the Office UI responsive during long command waits is more important than preserving the non-reentrant wait model. Enabling it allows worksheet events, ActiveX handlers, `OnTime`, and other VBA callbacks to run while a command is in progress; nested operations may therefore be rejected by the wrapper/communicator re-entry guards.

```VBA
' Default: non-pumping correlation waits
Debug.Print bidi.AllowUiPump   ' False

' Opt in when UI responsiveness is required during long waits
bidi.AllowUiPump = True
```

This setting applies to guarded connection/command waits. Short Discovery Log recording through `RecordEventsForSeconds` retains its own UI-yield behavior.

#### StartDiscoveryLog([excludeImagesAndCss], [captureUserActions], [capturePopupActions])

Records events occurring inside the browser in an "AI-decipherable format." By feeding the saved logs to Gemini or ChatGPT, you can achieve "AI-Ready" debugging where error causes and suitable synchronization conditions can be analyzed.

The Discovery Log records network responses, DOM changes, suppressed background noise, SPA stability margins, and signal activity. This makes it easier to determine:

* Which API responses should be monitored with `ArmNetworkSignal`
* Which containers should be monitored with `ArmContentSignal`
* Which elements are suitable for `ArmVisibilitySignal`
* Which background communications should be ignored
* Which resources may be safely blocked
* Whether the current wait thresholds are appropriate
* Which element an action chose when its XPath matched several (`[LOCATE-PREFER-VISIBLE]`), and why a trusted click fell back (`[TRUSTED-HITTEST]`)
* Which URL the run started from (`[NAV-TARGET]`), and whether a delay was spent on context recovery (`[RECOVERY]`)
* Which actions started a file download, and whether the browser reported it complete (`[DOWNLOAD-WILL-BEGIN]` / `[DOWNLOAD-END]`)

The log does not record the text typed into fields. When giving a log to an AI, also tell it what you typed; the log's analysis request tells the AI to ask for values it cannot find.

```VBA
' Start log recording (excluding noisy image/CSS logs)
bidi.StartDiscoveryLog excludeImagesAndCss:=True

' (Execute operations...)
```

Recording continues until `StopAndSaveDiscoveryLog` is called.

* **excludeImagesAndCss** (Boolean): Leave common image/CSS entries out of the log (Default: True). It filters log entries only and does not block the resources.
* **captureUserActions** (Boolean): Record the elements operated by hand (Default: False). See below.
* **capturePopupActions** (Boolean): Also record actions in popups and new tabs opened from the recorded page (Default: True). It takes effect only with `captureUserActions:=True`; pass `False` to record the recorded tab and its frames only. See [Recording popups and new tabs](#recording-popups-and-new-tabs).

##### Recording the elements you operate

With `captureUserActions:=True`, the wrapper installs a small listener script in the page and in every frame under it, before the page loads. Each `pointerdown`, `click`, `focusin`, and `change` you make is written to the log as a `[USER-ACTION]` line:

```
[5.35s] [USER-ACTION] realm=... | seq=1 | ctx=F52D85B6... | frameUrl=www.customs.go.jp/toukei/srch/jccht01j.htm | ctxUrl=www.customs.go.jp/toukei/srch/jccht00d.htm | event=pointerdown | target=<label for="la_imp"> | actionable=<label for="la_imp"> | text=輸入 | scope=document | ancestor1=<p class> | ancestor2=<div class> | ancestor3=<div id="contents"> | at=5.34s
```

A line describes the element and its context:

* The element's tag and locator attributes: `id`, `role`, `name`, `type`, `placeholder`, `title`, `for`, and `aria-*`. Of the `data-*` attributes, only `data-testid`, `data-test`, `data-qa`, `data-cy`, and a date-shaped `data-iso` keep their values; others keep only their names. Other attributes, such as `class`, keep only their names.
* The clickable ancestor, nearby ancestors, child labels, and the Shadow DOM host, when present.
* For a `<select>` change, the visible text of the chosen option (`selectedText`).
* For an element without an `id` among same-tag siblings, its position (`sibling=2/3`, counted as in the XPath `parent/button[2]`). The position is the one at the moment of the action; prefer text or attributes when they are distinctive.
* In `text=`, a non-breaking space in the page text appears as `\u00a0`. XPath `normalize-space()` does not treat it as a space; build the text with `ChrW(160)` in VBA, or match the words around it with `contains()`.
* The frame: `ctx` is the browsing context, `frameUrl` is the page's current location, and `ctxUrl` is the URL the frame was loaded from (`(pending)` until known). URLs keep only the host and path; the query and fragment are dropped.

Typed text is never recorded: a text field shows only `valueLen=` (its length). Button-type `INPUT` elements keep their displayed label. Tell the AI the text you typed.

```VBA
bidi.StartDiscoveryLog excludeImagesAndCss:=True, captureUserActions:=True
bidi.ExecuteNavigateAndGetStatus url
bidi.OpenDiscoveryStopTab               ' separate STOP tab
bidi.RecordEventsForSeconds 300         ' Operate by hand; STOP or closing the tab ends it early
bidi.CloseDiscoveryStopTab
bidi.StopAndSaveDiscoveryLog
```

`Main09` in `BiDi_Sample` does this. Keep in mind:

* A text field reports `change` when it loses focus. Switching to the STOP tab was enough in testing on Edge; if the last input is missing from the log, press Tab before clicking STOP.
* Actions in popups and new tabs opened from the recorded page are recorded too; see [Recording popups and new tabs](#recording-popups-and-new-tabs).
* `alert`, `confirm`, and `prompt` dialogs are recorded as `[USER-PROMPT-OPENED]` and `[USER-PROMPT-CLOSED]`: the dialog type, the session setting (`handler=`), and OK or Cancel (`accepted=`). Dialog text and typed text are not logged, only their lengths. With `svbaIgnore`, as in `Main09`, a dialog waits for you; with the default setting the browser closes it at once (`handler=dismiss`), and `accepted=` then shows that automatic choice. DOM sampling pauses while a dialog is open (`promptPollPauses` in `[RECORDER-QUEUE-STATS]`).
* `event=focusin` means only that an element gained focus. It also appears after a Tab key press, when focus returns to the opener after a popup closes, when a JavaScript dialog closes, and whenever the browser window or tab regains focus (then on the element that last had focus). Do not replay it alone as a click or key press.
* `actionable=(none)` means no button, link, form control, label with a control, or ARIA widget was found on the event path, for example a click on the page background. Such a line describes only the element itself, with `targetText=` when its visible text is a short label.
* The start and end of a download are recorded too; see [Recording downloads](#recording-downloads). Edge may also log `[NAV]` lines for `downloads-hub/` from its own download panel; these are not page navigations.
* A page shown again with the browser's Back button is not loaded anew, so it has no `[NAV]` lines; the log marks it with `[USER-ACTION-RESTORED]`. Replay that step with `ExecuteTraverseHistory -1`. The browser then re-sends that page's earlier actions; each is logged once and counted as `replayDropped` in `[USER-ACTION-STATS]`.
* Not recorded: drag-and-drop drops, scrolling, hover, individual key presses (Enter, Tab, Esc, arrows), and typing inside rich-text (`contenteditable`) editors. A `pointerdown` with no `[USER-ACTION-CONFIRM]` can be a drag, a scrollbar, or a text selection; do not replay it as a click.
* DOM sampling (`[SPA-ACT]`) pauses while the recorded tab navigates to another page, so a slow server does not delay the action and network lines. `navPollPauses` in `[RECORDER-QUEUE-STATS]` counts the pauses.
* URLs in a line (`href`, `src`, `frameUrl`) are resolved to absolute form and stripped of their query. They are not the page's literal attributes, so do not match them exactly with `@href='...'`; a relative `href` on the page will not match. Use an ancestor `id`, the visible text, or a distinctive part of the path instead.
* A click that the page performs itself with `element.click()` is recorded in the same form as a click you made. If one click of yours makes the page click other elements, the log shows all of them; tell the AI which clicks were yours.
* Some sites rewrite a frame in place with `document.open()`, which removes the listeners. `RecordEventsForSeconds` reattaches them about 0.3–0.5 s later and logs `[USER-ACTION-REHOOK]`. An action within that gap may be missed. The reattachment runs only inside `RecordEventsForSeconds`.
* `[USER-ACTION-STATS]` at the end of the log summarizes the counts. `rehookGone` counts frames that had already disappeared, for example after moving to another page; this is normal.
* Each action is numbered per page (`seq=`). At the end, the recorder checks the numbers: a missing number is logged as `[USER-ACTION-GAP]`, one lost just before STOP as `[USER-ACTION-SEQ-END]`, and a click confirmation whose pointerdown never arrived as `[USER-ACTION-CONFIRM-ORPHAN]`. `gapNumbers=0` with `seqEndChecked=1` in `[USER-ACTION-STATS]` means every action reached the log; `seqEndUnverified` counts pages that could not be checked at the end (for example after moving to another page), which means unknown, not lost.
* Labels, button text, and `selectedText` may contain personal information. Review the whole log before sharing it.
* If the listener script could not be removed at the end of a previous recording, `StartDiscoveryLog` raises an error. Close the browser and start a new session with a new `BiDiCommandWrapper`.

Call `StartDiscoveryLog` before `ExecuteNavigateAndGetStatus` to include the initial page load. The log then shows whether the page keeps loading data or rendering after the load event, which helps decide whether the first action after navigation needs an explicit signal.

##### Recording popups and new tabs

With `captureUserActions:=True`, actions in a popup or a new tab opened by the recorded page are recorded as well (`capturePopupActions`, default True). The listener script is registered for every new page, and the wrapper keeps the lines only from the recorded tab, its frames, and windows whose opener is already among them. A popup opened from another popup is therefore included, while the STOP tab and tabs opened from the address bar are not. A window joins the recording with a line like this:

```text
[5.71s] [USER-ACTION-SCOPE] status=added | ctx=D113A944... | via=originalOpener | opener=7F39C24A... | url=about:blank | source=contextCreated | at=5.47s
```

* **Which window:** `opener` is the context that opened the window. `[USER-ACTION]` lines from the popup carry its `ctx`, and `[NAV]` lines from any context other than the recorded tab's top page (its frames and popups) carry `ctx=other:<first 8 characters>`, as network lines already did. When replaying, open the popup with `ExecuteOpenNewContext` and pass the returned context ID to the actions inside it.
* **Late listeners:** A popup written with `document.write`, or a same-origin popup that reuses its first blank page, gets its listeners about 0.1–0.3 s after the page's content loads, logged as `[USER-ACTION-SCOPE] status=ensured`. An action within that gap may be missed, so wait for the popup to settle before operating it. Like the reattachment above, this runs only inside `RecordEventsForSeconds`.
* **Late scope:** An action that arrives before the wrapper knows which window it came from is held briefly and then logged with `scopeDeferred=true`. Its time stamp is the original one, so it can appear after later lines; order by time.
* **Counts:** `[USER-ACTION-SCOPE-STATS]` at the end of the log counts the windows added (`scopeContexts`, `openedContexts`) and the actions discarded from unrelated tabs (`outOfScopeDropped`). Their content is not logged.
* **`noopener` popups:** On Edge, a page opened with `rel="noopener"` had no `[RES]` line for its document in every test, and stays open at the end of the log. The log's `LEGEND` lists this as a known observation; it does not mean a wait was too short.

##### Recording downloads

`StartDiscoveryLog` subscribes to the browser's download events, so a download is written to the timeline whether you started it by hand or `ExecuteDownloads` started it:

```text
[DOWNLOAD-WILL-BEGIN] ctx=... | download=(missing) | navigation=00d51a00-... | filename=630272.xlsx | url=<normalized key>
[DOWNLOAD-END] ctx=... | download=(missing) | navigation=00d51a00-... | status=complete | filepath=630272 (1).xlsx
```

* **Pairing:** The two lines of one download share the `navigation` ID. Edge left `download` empty (`(missing)`) in every test; the pair is then matched by `ctx` + `navigation`.
* **Privacy:** In the saved log, `url` goes through the same normalization as network keys, which removes most query values, and `filepath` is only the file name. Normalization keeps `rpcids` and identifier-shaped `action` values and does not touch the path, so review the log before sharing it. The Immediate Window (with `DebugMode`) still shows both in full.
* **Status:** `complete` and `canceled` are the browser's report; the file on disk is not checked. A `[RES] 200` followed by `[ERR] net::ERR_ABORTED` for the same file is often just the handoff to the download manager and does not by itself mean success or failure.
* **Availability:** The `CONFIG` line shows `downloadEvents=on`. If the browser refuses the subscription it shows `unavailable` and the recording continues without download lines; a log without download lines then says nothing about whether a download happened.
* **Replay:** Use `ExecuteDownloads` for each click followed by `[DOWNLOAD-WILL-BEGIN]`.

#### OpenDiscoveryStopTab

Opens a separate tab titled *BiDi Recorder - Stop* with a **STOP RECORDING** button, then brings the recorded tab back to the front. Returns the new tab's browsing-context ID. Call it after `StartDiscoveryLog` and the first navigation, and before `RecordEventsForSeconds`.

While `RecordEventsForSeconds` runs, it returns early when:

* **STOP RECORDING is clicked:** logged as `[DISCOVERY-STOP] source=control-tab`.
* **The STOP tab is closed:** logged as `[DISCOVERY-STOP] source=control-tab-closed`.

If neither happens, it runs for the given seconds and logs `[DISCOVERY-STOP] source=time-limit`. `[DISCOVERY-CONTROL] status=ready` marks when the tab was opened.

Nothing is added to the recorded page. The button lives in the separate tab, and the stop message is accepted only from that tab and only with the token of the current recording, so the recorded page cannot end the recording. The STOP click is not written as a `[USER-ACTION]`. It works with or without `captureUserActions`.

Only one STOP tab can be open at a time. `StartDiscoveryLog` raises an error while a STOP tab from the previous recording is still registered; call `CloseDiscoveryStopTab` first.

#### CloseDiscoveryStopTab

Closes the STOP tab opened by `OpenDiscoveryStopTab`. If the user already closed it, nothing is sent. It does not stop the recording; call it before `StopAndSaveDiscoveryLog`. Calling it when no STOP tab is open does nothing.

#### DiscoveryStopRequested

`True` when the last recording was ended from the STOP tab, by the button or by closing the tab. `False` when it ran to its time limit.

```VBA
bidi.RecordEventsForSeconds 300
If bidi.DiscoveryStopRequested Then Debug.Print "Stopped by the user"
```

#### StopAndSaveDiscoveryLog([filePath])

Stops Discovery Log recording and saves the captured timeline to the specified file. Before recording is disabled, the method drains queued events so that events already received by the communicator are not omitted from the saved log.

* **filePath** (String): Optional output path (Default: `.\discovery_log.txt`). Relative paths are resolved against the document/project location. If the file already exists, it is overwritten.

The log is saved as UTF-8 without a byte-order mark (BOM) and includes the analysis request, configuration details, signal diagnostics, suppressed-noise summary, and the recorded timeline.

Near the end of the log, the `[RECORDER-QUEUE-STATS]` line shows whether the Recorder kept up with the browser. If `asyncLossSinceStart` is not 0, some events were lost; the part lost because a single message exceeded the 5 MiB receive limit is shown in parentheses, for example `asyncLossSinceStart=2 (transportOversize=2, critical=0)`. Such messages are usually image requests whose URL is a huge `data:` URI, and this loss is expected. Since v8.0 other causes are listed when nonzero, such as `parsedOversize=` for an event over the 512 KiB parse limit. `critical=0` means no context, download, or file-dialog event was lost, so the loss did not affect waits or captures.

Since v8.2, the communicator's event queue is enlarged while recording (`fifoCap=20000`, `fifoByteCap=134217728`, that is 20,000 events and 128 MiB) and restored when the recording stops, so a page that loads thousands of resources at once does not lose events. `maxFifoBytes` shows the peak amount held. If the queue still overflows, the loss is listed as `fifoOverflow=n`, and `(byBytes=m)` tells how many of those were discarded because of the size limit rather than the count limit. `[FIFO-PHASE]` lines show where it happened: during navigation (`nav-end`), while waiting for the URL to settle (`url-stable-end`), during the SPA wait (`spa-end`), or while you operate the page (`manual-drain`).

With `captureUserActions`, the method first removes the recorder's listeners from every frame. Each frame gets at most 2 seconds to answer. A frame that does not answer, typically an embedded social-media button, is named in a `[USER-ACTION-CLEANUP-WARN] ctx=...` line and the save continues; the listeners left there do nothing after the recording ends.

```VBA
' Stop recording and save the AI-ready log
bidi.StopAndSaveDiscoveryLog "C:\temp\discovery_log.txt"
```

The saved file can then be provided to an AI to support diagnosis and wait-condition design. In other words, the Discovery Log is not merely an execution log. It is a diagnostic tool for discovering what should be waited for when automating unknown third-party SPA sites.

# 4 Operation from a launched browser

Based on experiments with the following code, I confirmed that WebDriver BiDi can be enabled and events can be detected even from an already launched instance of Edge.

```VBA
'=================================================
' Automatically operate a browser in a logged-in state via remote debugging.
' Start from an already launched state via a shortcut.
'=================================================
' Set the shortcut target as follows:
' "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe" --remote-debugging-port=9222 --user-data-dir="C:\EdgeDebugProfile"
'=================================================

Dim caps As SeleniumVBA.WebCapabilities
  
Set driver = SeleniumVBA.New_WebDriver
driver.StartEdge
    
Set caps = driver.CreateCapabilities(initializeFromSettingsFile:=False)
caps.SetDebuggerAddress "localhost:9222"
  
' Enable BiDi (Required to be True for this program)
caps.EnableBiDiMode
    
driver.OpenBrowser caps

' (Continued...)
```

> **Note:** Pages that were already open before `ConnectTo` are not covered by the Global Shadow DOM Unlocker. Reload such a page before using `searchShadow:=True` on closed ShadowRoots.

# 5 The JavaScript-First Strategy

In the `BiDiCommandWrapper` class, we adopt a strategy of "delegating to JavaScript" via `script.callFunction` rather than firing repetitive, native BiDi commands.

This approach compensates for VBA's single-threaded nature and minimizes communication overhead. Below are the three primary advantages of offloading processing to JavaScript.

### 1. Drastic Reduction in Round-trips (Preventing VBA Freezes)

The greatest challenge in VBA automation is the "Excel is not responding" state caused by synchronous communication latency.

A typical sequence—Find Element → Get Coordinates → Scroll → Click—requires at least four round-trips if executed using individual BiDi commands.

By wrapping this logic into a single JavaScript snippet and sending it via `script.callFunction`, the entire process is completed internally by the browser. VBA only needs to send one command and wait for a single response, significantly reducing round-trips and the risk of UI stalls.

The Shadow DOM search follows the same strategy: the recursive walk through every ShadowRoot and the XPath evaluation in each root are completed inside one `script.callFunction`, however deeply the target is nested.

Command-correlation waits intentionally do **not** pump Office messages by default (`AllowUiPump=False`). This avoids unexpected VBA re-entry. For unusually long synchronous commands, callers can explicitly set `bidi.AllowUiPump = True` when UI responsiveness is required and re-entry is acceptable.

### 2. Minimizing Data "Translation" Costs

The raw data returned by WebDriver BiDi often consists of deeply nested and complex JSON structures. Parsing these in VBA is CPU-intensive and leads to overly complicated code.

To avoid this, we let the JavaScript side process the data and return a simplified string, such as:

```JavaScript
JSON.stringify({status: 'ok', value: isVisible})
```

Every script result passes through one stringification point (the Safety Shell), so the VBA side always receives a payload of the same predictable shape and only needs to unwrap it. This keeps the overall processing remarkably lightweight.

### 3. Implementing Advanced Logic Beyond BiDi Standards

The current WebDriver BiDi specification is still evolving and lacks high-level features that are essential for stable automation, such as "Is the element visible to the user?" (Visibility) or "Has network activity ceased?" (Network Idle).

Advanced monitoring—such as using `MutationObserver` to track DOM changes or hooking into `fetch`/XHR to monitor traffic—can only be performed by JavaScript within the browser context.

We utilize BiDi primarily as a "high-speed tunnel" to inject JavaScript, allowing the browser's native capabilities to handle the complex logic.

### Summary

By offloading suitable logic to JavaScript, SeleniumVBA reduces communication bottlenecks and complex VBA-side parsing while retaining explicit control over synchronization, timeouts, and Office UI pumping. This provides a robust browser-control model for the VBA environment without relying on fixed delays.r BiDi" src="https://github.com/user-attachments/assets/98dc532f-9e1a-4607-8dd3-856db6288404" />

(2) Add the following description to the main routine of your standard module. That is all. Introduction has become significantly easier from ver. 7.2.

```vb:VBA
Dim driver As WebDriver: Set driver = New WebDriver
With driver
    
  ' Start
  .StartChrome
    
  ' Browser startup settings (for both Chrome and Edge)
  Dim caps As WebCapabilities: Set caps = .CreateCapabilities
  caps.EnableBiDiMode ' WebDriver BiDi becomes enabled
     
  ' Open
  .OpenBrowser caps

  ' Perform WebSocket communication to use WebDriver BiDi
  Dim bidi As New BiDiCommandWrapper
  bidi.ConnectTo .GetWebSocketUrl

  ' Typing "bidi." will display BiDi-specific methods
  bidi.
```

(3) Set the VBE error trapping to "Break on Unhandled Errors."

<img width="752" height="504" alt="WebDriver BiDi" src="https://github.com/user-attachments/assets/3cde0140-35fa-42eb-a227-24d64588439f" />

# 2 Getting Started: Build an Automation Module from a Manual Recording

Operate the target site by hand in the browser, and you have what an AI needs to write the code: the Discovery Log. In most cases you do not need to look up XPaths yourself.

## (1) Preparation

Once the setup in section 1 is done, you are ready. The published `SeleniumVBA_BiDi.xlsm` is already set up.
Use `Main09` in the standard module `BiDi_Sample`. In the VBE, place the cursor inside `Main09` and press F5.

## (2) Record

1. When `Main09` starts, an input box asks for the URL of the page to record (default: `https://note.com/`).
2. The page opens, and a separate tab with a **STOP RECORDING** button appears. The recorded tab then comes back to the front.
3. Wait until the page has finished loading, then perform the actions you want to automate by hand. Right after moving to another page, buttons and input fields can appear a moment later even when the page looks loaded; wait until the element you want is on screen before operating it. After each action, wait until the page has settled before starting the next one. Each action's requests and screen changes then form a separate block in the log, and the AI can tell the actions apart.
4. When you have finished, switch to the STOP tab and click the button (closing the tab with × also ends the recording). If you do neither, the recording ends 300 seconds after the STOP tab opened.
5. `discovery_log.txt` is saved in the same folder as the workbook.

> **After typing last:** A text field reports its value when it loses focus. If the last input is missing from the log, press Tab before clicking STOP.
> **Popups and new tabs:** Actions in a popup or a new tab opened by the recorded page are recorded too. Wait for a popup to settle before operating it, as with any page.  
> **Dialogs:** `alert`, `confirm`, and `prompt` dialogs stay open until you answer them (`Main09` creates the session with `svbaIgnore`). The log records the dialog type and whether you chose OK or Cancel; for `prompt` it keeps only the length of what you typed, so tell the AI the text.  
> **Not recorded:** drag-and-drop drops, scrolling, hover, individual key presses (Enter, Tab, Esc), and typing inside rich-text (`contenteditable`) editors. Tell the AI about such steps yourself.

## (3) Give the log to an AI

Give the AI these three files:

* `discovery_log.txt`
* `BiDiCommandWrapper.cls`
* `BiDi_Sample.bas`

Here is an example request. Copy it as is and change only the last line.

```text
Create a new standalone standard module (.bas) that replays the actions recorded in discovery_log.txt.
Use BiDiCommandWrapper.cls and BiDi_Sample.bas as references, and follow these rules:
- Number each action you infer from the log and describe it in a comment (for example: ' [3] Type the origin and pick a suggestion)
- Immediately before each action whose completion matters, arm the completion signal identified in the log
- Build each XPath from that action's [USER-ACTION] line, using id, aria-label, role, name, placeholder, data-testid, or a label's text. Mark uncertain XPaths in a comment. If an action has no [USER-ACTION] line, use DOM paths in the log as clues
- Do not match href or src from a [USER-ACTION] line exactly (use an ancestor id, the visible text, or a distinctive part of the path)
- For each click followed by [DOWNLOAD-WILL-BEGIN], use ExecuteDownloads instead of ExecuteClick
- For actions in a context listed by [USER-ACTION-SCOPE] status=added, open that popup with ExecuteOpenNewContext and operate it with the returned context ID
- If the button that opens a popup is inside a frame, pass that frame's context ID as ownerContextId to ExecuteOpenNewContext
- Do not wait for network idle on a click that closes its own popup
- For each [USER-PROMPT-OPENED], follow the JS dialog rules at the end of the log's ANALYSIS REQUEST (create the session with svbaIgnore and arm the answer before the action)
- Record a Discovery Log for re-verification: call StartDiscoveryLog (without captureUserActions) before the first navigation, and save it with StopAndSaveDiscoveryLog ".\discovery_log_replay.txt" at the end, also when the run stops on an error. Put a constant at the top of the module to turn recording on or off
- Use only APIs and arguments that can be verified in the supplied source code
Text I typed: "Sapporo" in the origin field
```

`discovery_log.txt` contains its own ANALYSIS REQUEST, which asks the AI to review noise filtering (IGNORE / BLOCK), wait times, and early STABLE results, so the request above does not need to repeat them.

The log records only the length of typed text, so tell the AI what you typed in the request. When a value is missing from the log, the AI asks you for it; answer its questions.

A page sometimes clicks other elements by itself when you click once (for example, a page that starts several downloads from one click). Such clicks are recorded in the same form as the clicks you made. If you do not tell the AI which clicks were yours, the generated code may repeat the page's own clicks.

Continue the following steps in the same AI conversation.

## (4) Run

Import the module the AI created into the workbook (VBE: File → Import File), then press F5.

## (5) When it does not work

An `Element not found` error means an XPath did not find its element. A common cause is an XPath that matches a link's `href` exactly.

```VBA
' Example that is not found
bidi.ExecuteClick "//a[@href='https://example.jp/menu/']"
```

The `href` in the log has been resolved to an absolute URL by the browser and stripped of its query. It can differ from the value written in the page's HTML, so an exact match may fail. Using an ancestor's id from the same log line, such as `ancestor1=<li id="nav3">`, the XPath can be rewritten as follows.

```VBA
' Rewritten with the ancestor's id
bidi.ExecuteClick "//li[@id='nav3']//a"
```

If an element is found but the click has no effect, although the same click worked during the recording, the site may ignore JavaScript clicks. Recorded clicks are real mouse clicks, while `ExecuteClick` uses `element.click()` by default. Set `bidi.UseTrustedClick = True` before that click (see [ExecuteClick](#executeclickxpath-searchtimeoutms-waitnetworkidle--contextid)).

If typed text appears in the field but the page does not react (no search, no suggestions, and an armed response never arrives), first check the XPath and `contextId`. If they are right, the site may ignore JavaScript input. Set `bidi.UseNativeKeys = True` before that input (see *ExecuteInputValue* in section 3).

If `UseTrustedClick = True` or native key input raises `... is not available in context ...: this tab does not answer context-targeted commands`, the action runs in a tab that answers only through its window realm (see *Basic Rules* in section 3). Use the default JavaScript click or input there.

If a click stops for about 30 seconds and then fails with Err 604 while a JavaScript dialog stays open, the dialog's answer was not set. Check that the session is created with `caps.SetUnhandledPromptBehavior svbaIgnore` and that `bidi.ArmUserPromptAnswer` comes right before that click (see *JS dialogs* in section 2 of the API details).

If that still does not work, open the browser's DevTools (F12), show the intended element and two or three levels of its ancestors in the Elements panel, and give the AI a screenshot. The element to operate is often a parent of the visible text. If an attribute value is long or easy to misread, also paste that value or the element's outerHTML as text. Ask the AI to build the XPath from stable attributes and to make sure it matches the visible element, not a hidden duplicate.

## (6) Re-run with recording and refine

Run the module with recording enabled and give the new log (`discovery_log_replay.txt`) to the AI. The manual recording, `discovery_log.txt`, is kept. Have it check that the signals arrived (`[SPA-SIGNAL-HIT]`) and that no wait finished too early (`[SPA-CONSENSUS-SUSPECT]`), and ask it for fixes.

A successful wait does not mean the data is right. After important steps, also have the AI add checks of counts or text. Repeat until the workflow runs reliably.

## (7) Sites that require login

On sites with multi-factor authentication or similar checks, log in by hand and automate only the steps after it. `Main04` in the sample shows this pattern: `ExecuteIsUrlContains` waits until the URL changes to the logged-in page before continuing. No password needs to be kept in the code or the environment.

When asking the AI, say: "Start like Main04: let me log in by hand, and continue when the URL contains ___." `Main04` waits up to 30 seconds for the login, so lengthen the wait if needed.

## (8) Before sharing a log

The log keeps button and label text, the text of chosen options, and the URL entered at startup (`[NAV-TARGET]`, recorded as is, query included). Review the whole log for personal or internal information before giving it to an AI or publishing it.

# 3 Wrapper Functions

In this article, I will introduce particularly powerful and practical major APIs from the VBA class `BiDiCommandWrapper`, which fuses the WebDriver BiDi protocol and CDP (Chrome DevTools Protocol).

This page reflects the **v8.1** API and runtime behavior.

## 📐 Basic Rules

**Locators:** Every API that targets an element takes an **XPath**. To search inside Shadow DOM, add **`searchShadow:=True`** to the same method; there is no separate Shadow method family. `AddIdleIgnoreSelector` (and the equivalent `IgnoreSelectors` property) is the only entry point that takes a CSS selector: it does not target an element for an action, but filters DOM mutations out of SPA-idle detection.

**Multiple matches:** When an XPath matches several elements, `ExecuteClick`, `ExecuteInputValue`, `ExecuteSelectValue`, and the triggers of `ExecuteDownloads`, `ExecuteOpenNewContext`, and `ExecuteSetFileSelectionViaDialog` use the **first visible** match. With no visible match, the first match is used. Readers (`ExecuteGet*`, `ExecuteIsElementVisible`) and `ExecuteSetFiles` always use the first match in document order. Set `bidi.PreferVisibleMatch = False` to use the first match in document order everywhere.

**No element objects:** The wrapper does not keep element references. Each call resolves the element from its XPath at that moment, so no stale object is left behind after the page re-renders or navigates. Write XPaths on stable attributes (`id`, `data-*`, `aria-label`) rather than positions. SeleniumVBA's own `WebElement` remains available from the `WebDriver` object.

**Wait deadline:** `maxTimeoutMs` is the real upper limit of a wait. Every command the wait sends to the browser, including retries and recovery after a page navigation, is kept within the remaining time. A lost session is reported as `vbObjectError + 1030`, not as a timeout. `WaitForUrlStability` is outside this rule and keeps its own timing.

**How clicks are made:** By default, `ExecuteClick` clicks with JavaScript `element.click()`. Set `bidi.UseTrustedClick = True` only for sites that need native pointer clicks. File dialogs, new tab/window capture, and download triggers always use native pointer clicks, regardless of this setting. Likewise, `ExecuteInputValue` types with JavaScript by default; set `bidi.UseNativeKeys = True` only for sites that need native key input.

**Tabs that answer only through their window realm:** On some sites a tab opened from the page does not reply to commands addressed to the tab, while scripts sent to its window realm still run. The J-PlatPat detail view (Edge) behaves this way, whether it is opened by automation or by hand. The wrapper notices this on the first action in such a tab (about 2.5 s, once per page) and sends that tab's element lookups and scripts to its window realm, so element actions, readers, the SPA wait, and stale-element recovery work as in any other tab. Commands that can only be addressed to the tab itself are unavailable there: `UseTrustedClick = True`, native key input (`UseNativeKeys = True` or `useNativeKeys:=True`), and file selection raise an error at once, and native-click triggers (new tab/window capture, downloads), navigation, history traversal, and `ArmUserPromptAnswer` are not supported in that tab. The Discovery Log shows `[CONTEXT-ROUTE] route=realm` for such a tab. Other tabs, windows, and frames keep the normal route.

---

## 📋 Key API List

| Category | API Name | Overview (Detailed Version) |
| :--- | :--- | :--- |
| **Navigation** | `ExecuteNavigateAndGetStatus` | Navigates and, by default, returns the actual correlated HTTP status of the main document. Missing HTTP-status correlation or navigation failure is surfaced as an error; `requireHttpStatus:=False` performs navigation without status capture and returns an empty string. |
| | `ExecuteTraverseHistory` | Moves backward or forward through browsing history by a signed delta. After the BiDi command returns, the wrapper performs bounded URL/SPA synchronization without replaying an ambiguous state-changing traversal. |
| **Element Operation** | `ExecuteClick` | Scrolls into the display area, focuses, and clicks. It automatically waits for communication to stabilize after the action, enabling extremely stable operation. |
| | `ExecuteInputValue` | Performs guarded text input for modern controlled inputs. The default path inserts text character by character after focus/target validation; optional native WebDriver BiDi key actions are also available. |
| | `ExecuteSelectValue` | Operates both standard `<select>` elements and custom dropdowns exposing visible `role="option"` items. Standard selects support Value or display-text selection; custom options are resolved strictly by visible text. |
| | `ExecuteSetFileSelectionViaDialog` | Handles file-selection flows where clicking a visible trigger opens a native file chooser and the underlying `input[type=file]` may be short-lived. It captures `input.fileDialogOpened`, applies the selected file(s) with BiDi `input.setFiles`, and then performs SPA synchronization. A completion signal is strongly recommended once site-specific completion evidence is known; without one, the operation can run in ungated discovery mode so the Discovery Log can reveal suitable completion evidence. |
| | `ExecuteRegisterAutoClicker` | Uses WebDriver BiDi `script.addPreloadScript` to station a "silent observer" inside the browser. It clicks elements as soon as they appear without waiting for VBA communication. This is useful for high-speed SPA redirects or transient pop-ups, including pop-ups built inside Shadow DOM (`searchShadow:=True`). |
| **JS Dialogs** | `ArmUserPromptAnswer` | Sets the answer to the next `alert`, `confirm`, or `prompt` dialog (OK or Cancel, and the text for `prompt`) **before** the action that opens it. The session must be created with `svbaIgnore`. |
| | `WaitUserPromptAnswer` | Waits until the browser has accepted the armed answer and returns `True` when it has. |
| | `DisarmUserPromptAnswer` | Removes an armed answer that no dialog used. Call it after every armed action, also on the error path. |
| | `UserPromptAnswerState` / `UserPromptAnswerStatus` | The outcome of the last armed answer, as one word or as a detailed line for diagnostics. |
| | `ExecuteHandleUserPrompt` | Answers a dialog that is already open while no action is waiting on it. |
| **Download** | `ExecuteDownloads` | Executes one or more download triggers through a unified batch API. Each accepted `browsingContext.downloadWillBegin` is correlated with its matching `browsingContext.downloadEnd`; single and multiple downloads use the same result structure, and ambiguous trigger outcomes are not replayed. |
| | `SetDownloadFolder` | Sets a global download destination for the current browser session through `browser.setDownloadBehavior`. The destination folder must already exist. |
| | `SetDownloadDenied` | Denies browser downloads through `browser.setDownloadBehavior`. A denied transaction remains observable through `ExecuteDownloads` with transaction status `canceled`; the enclosing batch reports `failed` when any accepted transaction is canceled. |
| | `ClearDownloadBehavior` | Clears the wrapper-owned global download behavior override and restores the browser/default download policy. Shutdown also performs best-effort cleanup when an override remains active. |
| **Information Retrieval** | `ExecuteGetText` | Returns normalized `textContent` from the first element matching the XPath. Consecutive whitespace is collapsed and leading/trailing whitespace is removed. |
| | `ExecuteGetAttribute` | Returns an element attribute. A missing attribute is returned as `Null`, while an existing empty attribute is returned as an empty string. |
| | `ExecuteGetProperty` | Returns a scalar DOM property such as `value`, `checked`, or `selectedIndex`. Strings, Booleans, numbers, and `Null` are supported. |
| | `ExecuteGetOuterHtml` | Returns the complete `outerHTML` of the first element matching the XPath, which is useful for diagnostics and structural inspection. |
| **Special/Hierarchical** | `GetIframeContextIdByUrl` | **Identifies iframe by URL.** By passing the obtained ID to other methods, you can operate directly inside the frame without using SwitchTo. |
| | `ExecuteFindWindowContextId` | Finds an already-created popup, new tab, or window by a partial URL or title and returns its `contextId`. It waits internally for the target context, so an external fixed delay is normally unnecessary. |
| | `ExecuteOpenNewContext` | Resolves and clicks one trigger exactly once, captures the newly created top-level browsing context through `browsingContext.contextCreated`, correlates it with the owner context, and returns detailed tab/window metadata. |
| | `SetMainContextId` | Explicitly pins a surviving top-level browsing context as the wrapper's main context. Child contexts and unknown context IDs are rejected. |
| | `GetMainContextId` | Returns the currently pinned main browsing context. If that pinned context has been destroyed, the wrapper reports the lost-main-context state rather than silently switching to another window. |
| | `ExecuteGetTitleByContextId` | Reads `document.title` from an explicitly specified browsing context without changing the wrapper's pinned main context. |
| | `ExecuteCloseContext` | Closes the specified browsing context. Closing the pinned main context also clears the wrapper's current main-context binding. |
| | `searchShadow:=True` | **A parameter, not a method.** Available on every API that takes an element XPath. The same XPath is searched in the document and in every nested ShadowRoot in one call; see the Shadow DOM section below. |
| | `ProbeShadowXPathSupport` | Checks on the current page whether the browser supports the XPath-based Shadow DOM search and returns the result as JSON. |
| **SPA Synchronization** | `ArmContentSignal` | Opens a one-shot completion gate when the subtree of an **existing element is rewritten**. This prevents the SPA wait from ending before delayed rendering begins. |
| | `ArmNetworkSignal` | Opens a one-shot completion gate when a matching API response arrives. This is useful when a specific response provides reliable evidence that an operation has completed. Responses that arrived before the arm and OPTIONS responses do not count; `requestMethod` can restrict the method. |
| | `ArmVisibilitySignal` | Opens a one-shot completion gate when a new or hidden element becomes visible. This is useful for result panels, dialogs, and dynamically inserted controls. |
| **Management/Optimization** | `AddIdleIgnoreSelector` | Excludes DOM mutations inside elements matching a CSS selector from SPA-idle detection. This is useful for clocks, animations, and other continuously updated regions that are unrelated to operation completion. |
| | `AddIdleIgnoreNetworkPattern` | Excludes matching network requests from SPA-idle detection. Because the requests are not blocked, telemetry and high-frequency background traffic can be ignored without changing page behavior. |
| | `ExecuteEnableResourceBlocking` | Blocks the loading of images, ads, etc. Minimizes network load and dramatically improves execution speed. |
| | `ExecuteWebExtensionInstall` | **Installs a browser extension dynamically** through WebDriver BiDi `webExtension.install`, with protocol-response validation. |
| | `AllowUiPump` | Controls guarded Office `DoEvents` during connection and command-correlation waits. Default: `False`. Set to `True` only when UI responsiveness is required during long synchronous waits and VBA re-entry is acceptable. |
| | `PreferVisibleMatch` | When an XPath matches several elements, actions use the first visible match (Default: `True`). Set `False` to use the first match in document order. |
| | `UseTrustedClick` | `False` (default): clicks with JavaScript `element.click()`. `True`: clicks with a native pointer click (`isTrusted=true`) after checking that the target is topmost at its center, and falls back to `element.click()` when it is covered. A target with no layout box yet is re-tested until it has one, within `maxTimeoutMs`. Enable only for sites that reject JavaScript clicks. |
| | `UseNativeKeys` | `False` (default): `ExecuteInputValue` types with JavaScript. `True`: later `ExecuteInputValue` calls that omit `useNativeKeys` use native key input. Enable only for sites that ignore JavaScript input. |
| **AI Collaboration** | `StartDiscoveryLog` | Records browser communication, errors, DOM changes, and SPA signal activity in detail. Outputs "AI-Ready" logs that LLMs such as Gemini or ChatGPT can use to diagnose causes and propose suitable wait conditions. |
| | `StopAndSaveDiscoveryLog` | Drains queued events, stops Discovery Log recording, and saves the result as a UTF-8 file without a BOM. The specified output file is overwritten if it already exists. |
| | `OpenDiscoveryStopTab` | Opens a **STOP RECORDING** button in a tab separate from the recorded page, to end a manual recording. |
| | `CloseDiscoveryStopTab` | Closes the STOP tab opened by `OpenDiscoveryStopTab`. |
| | `DiscoveryStopRequested` | `True` when the last recording was ended from the STOP tab, by the button or by closing the tab. |

---

## 🛠 Detailed Explanation of Each Major API

### 1. Navigation

#### ExecuteNavigateAndGetStatus(targetUrl, [waitNetworkIdle], [minStableMs], [maxTimeoutMs], [contextId], [requireHttpStatus])

Navigates to the specified URL. With `requireHttpStatus:=True` (Default), the wrapper temporarily observes `network.responseStarted`, correlates it with the navigation, and returns the **actual HTTP status of the main document as a String**. HTTP responses such as `"404"` are returned normally; navigation failures and cases where a real correlated HTTP status cannot be obtained raise an error instead of fabricating `"500"`.

When `waitNetworkIdle:=True`, the wrapper also performs its bounded SPA synchronization after the navigation. When `requireHttpStatus:=False`, HTTP-status capture is skipped; the navigation and optional settlement still run, and the method returns an empty string.

* **targetUrl** (String): Destination URL.
* **waitNetworkIdle** (Boolean): Whether to perform post-navigation SPA synchronization (Default: True).
* **minStableMs** (Long): Required quiet period after network and DOM activity stop (Default: 500 ms).
* **maxTimeoutMs** (Long): Maximum time allowed for the post-navigation synchronization (Default: 10000 ms; sanitized up to 600000 ms).
* **contextId** (String): Optional target tab or frame context.
* **requireHttpStatus** (Boolean): Whether a real correlated main-document HTTP status is required (Default: True). If False, the method returns `""`.

```VBA
Dim status As String

status = bidi.ExecuteNavigateAndGetStatus("https://example.com/dashboard")

If status = "200" Then
    Debug.Print "Navigation and SPA rendering successful"
Else
    Debug.Print "HTTP status: " & status
End If
```

> The post-navigation synchronization is the same SPA-idle wait used after actions, so it consumes a signal armed with `ArmNetworkSignal` before the call (see [Arming before navigation](#arming-before-navigation)). A post-navigation wait that ends in TIMEOUT does not raise an error; the method still returns the HTTP status. Check the Discovery Log (`[SPA-WAIT-END]`) when the wait result matters.

> While a Discovery Log is recording, this method writes `[NAV-TARGET] url=<targetUrl>` before navigating. The URL is logged exactly as given, query values and fragment included, so code generated from the log can open the same page. The line is not redacted; review it before sharing the log.

> This method returns the real correlated main-document HTTP status. It does not synthesize `"200"` / `"500"` results: protocol or navigation failures are raised as errors, while an actual HTTP error response such as `404` is returned as its real status.

#### ExecuteTraverseHistory(delta, [waitNetworkIdle], [minStableMs], [maxTimeoutMs], [contextId])

Moves backward or forward through the current browsing context's session history by calling the WebDriver BiDi `browsingContext.traverseHistory` command.

* **delta** (Long): Number of history entries to move. Use a negative value to go back and a positive value to go forward. `0` is invalid.
* **waitNetworkIdle** (Boolean): Whether to perform SPA synchronization after the traversal (Default: True).
* **minStableMs** (Long): Required quiet period after network and DOM activity stop.
* **maxTimeoutMs** (Long): Maximum time allowed for the post-traversal synchronization.
* **contextId** (String): Optional target tab or frame context.

```VBA
' Move back one history entry
bidi.ExecuteTraverseHistory -1

' Move forward one history entry
bidi.ExecuteTraverseHistory 1
```

The BiDi specification allows `browsingContext.traverseHistory` to return before the destination is fully restored. For this reason, the wrapper follows the command with bounded URL and SPA synchronization.

History traversal is state-changing. If a transport timeout, disconnection, or context-loss error makes the result ambiguous, the wrapper does **not** resend the command, recover it against another context, or retarget it to the current main context. This prevents an unintended second Back or Forward operation. When the restored page has a known completion condition, verifying a destination-specific element is still recommended.

### 2. Element Operation (Modern Framework Support)

> **Common trailing parameters:** Every method in this section and in sections 3 to 6 that takes an element XPath also accepts **`[searchShadow]`** (Default: False) as a trailing parameter, and all of them except `ExecuteUnregisterAutoClicker` and `GetAutoClickerScriptId` also accept **`[requireUnlocker]`** (Default: False). With `searchShadow:=True`, the XPath may also be an `Array` scope chain. They are omitted from the signatures in sections 2, 3, 5, and 6 for brevity; see "Shadow DOM Support" in section 5.

#### ExecuteClick(xpath, [searchTimeoutMs], [waitNetworkIdle], ..., [contextId])

Ensures execution in the order of "Auto-scroll to view" → "Focus" → "Click". Because it automatically performs synchronous waiting until any asynchronous communication triggered by the operation ends, extremely stable continuous operation is possible.

* **xpath** (String): XPath to identify the target element.
* **searchTimeoutMs** (Long): Maximum wait time for the element to appear (milliseconds).
* **waitNetworkIdle** (Boolean): Whether to wait for communication updates after clicking.

```VBA
' Reliable click including scroll and communication wait
bidi.ExecuteClick "//button[@id='submit-order']"

' The same click on a button inside Shadow DOM
bidi.ExecuteClick "//button[@id='submit-order']", searchShadow:=True
```

**How the click is delivered.** By default the wrapper clicks the element itself with JavaScript `element.click()`. With `bidi.UseTrustedClick = True`, it checks that the element is topmost at its center and sends a native pointer click (`pointerdown`, `mousedown`, `click`, all `isTrusted=true`), as a person would. If another element covers the target, such as a suggestion list or a banner, it clicks the element itself with `element.click()` instead and records the reason in the Discovery Log as `[TRUSTED-HITTEST]`. If the target has no layout box yet (for example a control in an iframe that is still off-screen), the check scrolls it into view and is repeated until the target has a box, within the action's `maxTimeoutMs`; the Discovery Log records this as `[TRUSTED-HITTEST-WAIT]`. The setting applies to `ExecuteClick` and the dropdown clicks of `ExecuteSelectValue`. `ExecuteRegisterAutoClicker` always clicks with JavaScript.

Use native pointer clicks only for sites that ignore JavaScript clicks, for example a control that reacts to `pointerdown`/`mousedown` or rejects untrusted events. The *Click* page of UI Testing Playground is one: its button changes color only with `UseTrustedClick = True`. Clicks in a manual recording are always real mouse clicks, so a click that worked while recording but does nothing on replay points to this setting. They can also break a site: on Google Flights they made the search results fail. Whether a site breaks cannot be detected in advance; run the scenario with `True` and `False` and compare the results and the Discovery Log.

```VBA
' Native pointer clicks (opt-in)
bidi.UseTrustedClick = True
bidi.ExecuteClick "//button[@aria-label='Search']"
```

**When the XPath matches several elements.** Modern sites often keep hidden copies of dialogs and menus, so a simple XPath can match an invisible element first. Actions use the first visible match, so the XPath does not need positional indexes or `aria-hidden` filters.

```VBA
' Matches a hidden 0x0 "Done" button and the visible one; the visible one is clicked
bidi.ExecuteClick "//button[contains(., 'Done')]"
```

#### ExecuteInputValue(xpath, valueToSet, [searchTimeoutMs], [waitNetworkIdle], [minStableMs], [maxTimeoutMs], [contextId], [useKeyEvents], [useNativeKeys], [selectAllFirst])

Inputs text while protecting against stale or replaced input targets. The default `useKeyEvents:=True` path focuses the control and inserts the requested text character by character, allowing controlled inputs to observe progressive changes instead of relying on a single `.value` overwrite.

If `useNativeKeys:=True`, the method uses WebDriver BiDi `input.performActions` for native key input. If `useKeyEvents:=False`, it uses the historical JavaScript `execCommand`/fallback input path. `useNativeKeys` takes precedence when both options are specified.

`bidi.UseNativeKeys = True` makes native key input the default for later calls that omit `useNativeKeys`. An explicit `useNativeKeys` argument still decides, and so does `useKeyEvents:=False` when `useNativeKeys` is omitted. The VBE shows the parameter as `UseNativeKeys`, the same name as the property; VBA names are not case-sensitive, so `useNativeKeys:=True` works as before.

Before typing, the default and `useKeyEvents:=False` paths wait until the focused element is a text field: a `<textarea>`, or an `<input>` whose type is `text`, `search`, `url`, or `tel` or that has no type. On other input types the wait runs to its 3-second limit, and `useKeyEvents:=False` then falls back to the default path, which the Discovery Log records as `[INPUT-BULK-FALLBACK]`.

`selectAllFirst:=True` (Default: False) prepends a native `Ctrl+A` chord before the requested keys, so the existing value is replaced by a real keyboard gesture. It applies only to native key input; the other input paths ignore it.

```VBA
' Default guarded character-by-character input
bidi.ExecuteInputValue "//input[@id='username']", "vba_user"

' Optional native WebDriver BiDi key actions
bidi.ExecuteInputValue _
    "//input[@id='username']", _
    "vba_user", _
    useNativeKeys:=True

' Native key input for every later call that omits useNativeKeys
bidi.UseNativeKeys = True
bidi.ExecuteInputValue "//input[@id='username']", "vba_user"
bidi.UseNativeKeys = False

' Native key input that first selects the existing value (Ctrl+A)
bidi.ExecuteInputValue _
    "//input[@id='username']", _
    "vba_user", _
    useNativeKeys:=True, _
    selectAllFirst:=True
```

#### ExecuteSelectValue(xpath, valueOrText, [selectByText], [searchTimeoutMs], [waitNetworkIdle], [maxTimeoutMs], [contextId])

Operates both standard HTML `<select>` elements and custom dropdown controls.

For a standard `<select>`, the method can select by internal Value or by displayed text and dispatches the required change/input events. For a non-`select` dropdown, it opens the control and resolves a **unique visible `role="option"`** whose normalized text exactly matches `valueOrText`; ambiguous visible matches are rejected instead of guessed.

```VBA
' Standard <select>: select by displayed text
bidi.ExecuteSelectValue _
    "//select[@name='calselect']", _
    "2026年03月", _
    True

' Custom dropdown: open the control and choose a unique visible role=option
bidi.ExecuteSelectValue _
    "//*[@id='country-dropdown']", _
    "Japan"
```

#### ExecuteSetFileSelectionViaDialog(triggerXPath, filePaths, [searchTimeoutMs], [fileDialogTimeoutMs], [minStableMs], [maxTimeoutMs], [contextId])

Handles file-selection flows where the HTML `input[type=file]` is created only after the user-facing attachment button is clicked and may exist only for a very short time. Instead of requiring VBA to locate that transient input directly, this method follows the browser's file-dialog flow.

Internally, the operation proceeds as follows:

1. Resolves `triggerXPath` and clicks the trigger using a trusted WebDriver BiDi pointer action. If the trigger is not topmost at its center (for example, covered by a banner), the method raises `TrustedClickRequired` instead of clicking.
2. Suppresses the Chromium native file chooser with the narrowly scoped CDP command `Page.setInterceptFileChooserDialog(enabled=true, cancel=false)`.
3. Observes the WebDriver BiDi `input.fileDialogOpened` event.
4. Obtains `event.element.sharedId` from the event and applies the file path(s) using BiDi `input.setFiles`.
5. Releases the native-picker interception and performs the final SPA synchronization.

> **Important:** The name **FileSelection** is intentional. `input.setFiles` changes the selected files of the HTML file input; it does **not** by itself mean that the web application's upload or subsequent processing has completed.
>
> Once a reliable application-level completion condition is known, arming `ArmNetworkSignal`, `ArmContentSignal`, and/or `ArmVisibilitySignal` is strongly recommended. However, an arm is deliberately **not required** before calling this method.
>
> With no active completion signal, the method performs an ungated idle-only synchronization. When Discovery Log recording is enabled, this first run acts as a discovery pass: its DOM and network activity can be used to identify a suitable completion signal for the next run. This follows the project's log-driven **observe → arm → re-measure** tuning cycle.

* **triggerXPath** (String): XPath of the visible button or element that opens the file chooser.
* **filePaths** (Variant): File path or file paths to select. When multiple files are supplied, the target file input must support multiple selection.
* **searchTimeoutMs** (Long): Maximum time to find the trigger element (Default: 10000 ms).
* **fileDialogTimeoutMs** (Long): Maximum time to wait for `input.fileDialogOpened` after the trigger is clicked (Default: 10000 ms).
* **minStableMs** (Long): Required quiet period after the armed completion signal(s) have been satisfied.
* **maxTimeoutMs** (Long): Maximum time allowed for the final SPA synchronization.
* **contextId** (String): Optional target tab, popup, or iframe context. The completion signal must be armed for the same context.

```VBA
Dim attachPath As String
attachPath = "C:\temp\report.pdf"

' Optional but recommended once the site's completion evidence is known.
' Replace the URL pattern with one appropriate for the target site.
bidi.ArmNetworkSignal "/api/upload"

' Click the attachment button, capture the file-dialog event,
' select the file, and then perform SPA synchronization.
bidi.ExecuteSetFileSelectionViaDialog _
    "//button[@id='attach-file']", _
    attachPath
```

When the correct completion condition is not yet known, the method can also be run without an arm while Discovery Log recording is enabled:

```VBA
bidi.StartDiscoveryLog

bidi.ExecuteSetFileSelectionViaDialog _
    "//button[@id='attach-file']", _
    attachPath

bidi.StopAndSaveDiscoveryLog "C:\temp\discovery_log.txt"
```

Inspect the resulting DOM and network activity, choose a concrete completion signal, arm it, and then run the same operation again. An ungated `STABLE` result is diagnostic rather than proof that application-level processing completed, because both "the application finished" and "the application ignored the change" can end in a quiet state.

Use `ExecuteSetFiles` when the `input[type=file]` itself can be located reliably. Use `ExecuteSetFileSelectionViaDialog` when the normal user flow begins by clicking a visible attachment control and the actual file input is transient or otherwise difficult to address directly.

The trigger click and `input.setFiles` are state-changing operations and are not blindly replayed after an ambiguous result. If file selection succeeds but the final completion wait fails, the raised error indicates that application work may already have started, so the entire file-selection operation should not simply be retried.

#### ExecuteRegisterAutoClicker(xpath, [timeoutMs], [searchShadow], [requireUnlocker])

Registers a persistent JavaScript-based `MutationObserver` through WebDriver BiDi `script.addPreloadScript`. The script is installed for newly created documents and frames before ordinary VBA-side element lookup begins, allowing transient controls to be handled without waiting for an additional VBA round-trip.

```VBA
' Example: Handle a "Save Successful" popup that might appear after any action
bidi.ExecuteRegisterAutoClicker "//button[text()='Dismiss']"

' Proceed with standard automation without worrying about the popup timing
bidi.ExecuteClick "//input[@id='save-records']"
```

With `searchShadow:=True`, the AutoClicker also finds the target inside Shadow DOM, which is common for consent banners and pop-ups built as web components. In this mode it observes every open ShadowRoot and additionally checks every 100 ms until `timeoutMs`, so ShadowRoots attached after the page has loaded are also covered. This repeated walk through every ShadowRoot is the cost of the mode, so use it only when the target is actually inside Shadow DOM.

```VBA
' Consent button inside a web component
bidi.ExecuteRegisterAutoClicker "//button[normalize-space()='Accept']", searchShadow:=True
```

A Shadow registration is a separate registration from a normal one, even for the same XPath. Pass the same `searchShadow` value to `ExecuteUnregisterAutoClicker` and `GetAutoClickerScriptId`.

#### JS dialogs: ArmUserPromptAnswer(accept, [userText], [contextId])

A click that opens `alert`, `confirm`, or `prompt` does not return while the dialog is open, so an answer cannot be sent after the click. Set the answer first; the wrapper answers the dialog as soon as it opens, from inside the click's wait.

The session must be created with `unhandledPromptBehavior` set to ignore. With the default setting, the browser closes the dialog itself (as Cancel) before VBA can answer it.

```VBA
Set caps = driver.CreateCapabilities
caps.SetUnhandledPromptBehavior svbaIgnore      ' before OpenBrowser
caps.EnableBiDiMode
driver.OpenBrowser caps
' ...
bidi.ArmUserPromptAnswer True                  ' OK (False = Cancel)
bidi.ExecuteClick "//button[@id='delete']"
If Not bidi.WaitUserPromptAnswer() Then Debug.Print bidi.UserPromptAnswerStatus
bidi.DisarmUserPromptAnswer                    ' also on the error path

bidi.ArmUserPromptAnswer True, "abc"           ' prompt(): enter abc and click OK
bidi.ExecuteClick "//button[@id='rename']"
If Not bidi.WaitUserPromptAnswer() Then Debug.Print bidi.UserPromptAnswerStatus
bidi.DisarmUserPromptAnswer
```

* **accept** (Boolean): `True` = OK, `False` = Cancel.
* **userText** (String, optional): Text to enter in a `prompt` dialog. It is sent only to `prompt` and is cleared from memory once sent.
* **contextId** (String, optional): The tab whose dialog is answered (default: the current target tab). Dialogs from the frames that tab has when you arm are answered too. A dialog in another tab is left alone, and the arm stays.

One arm answers one dialog. It stays until a dialog uses it or `DisarmUserPromptAnswer` is called, so a dialog that the page opens a moment after the click (for example from a timer) is still answered; call `WaitUserPromptAnswer` before disarming in that case. An arm left behind would answer an unrelated dialog later, so disarm after every armed action, including the error path.

`WaitUserPromptAnswer([timeoutMs])` (default 10000 ms) keeps receiving until the browser acknowledges the answer and returns `True` only then. `UserPromptAnswerState` returns one word, and `UserPromptAnswerStatus` a detailed line:

| State | Meaning |
| :--- | :--- |
| `armed` | Waiting for a dialog. |
| `sent` | The answer was sent; the browser's reply has not arrived yet. |
| `answered` | The browser accepted the answer. |
| `protocol-error` | The browser rejected the answer; `UserPromptAnswerStatus` shows the error. |
| `auto-handled` | The session setting was not ignore, so the browser had already closed the dialog. Nothing was sent. |
| `disarmed` | Removed before any dialog used it. |
| `cleared` | The connection ended while armed. |
| `send-failed` / `hook-error` | The answer could not be sent. |

If no arm matches a dialog, the click waits until its command timeout (Err 604, about 30 seconds) and the dialog stays open. Close it with `ExecuteHandleUserPrompt accept, [userText], [contextId]`, which answers a dialog that is already open while no action is waiting on it.

The Discovery Log records each dialog as `[USER-PROMPT-OPENED]` and `[USER-PROMPT-CLOSED]`, each arm as `[USER-PROMPT-ARM]`, and an arm that no dialog used as `[USER-PROMPT-DISARM] unused=true`.

### 3. Download

#### ExecuteDownloads(triggerXpaths, [searchTimeoutMs], [timeoutMs], [contextId], [allowCrossContext])

Executes one or more browser-download triggers and observes the resulting transactions through WebDriver BiDi events.

The method accepts a single XPath String, a Variant array, or a `Collection` of non-empty XPath strings. Single and multiple downloads use the same execution path and return the same batch-shaped `Dictionary`.

Before any trigger is clicked, every XPath is resolved. The wrapper then arms one owner-context download batch and dispatches the resolved triggers sequentially through trusted clicks. A trigger covered by another element falls back to a JavaScript click, recorded as `[TRUSTED-HITTEST]` in the Discovery Log. It does not wait for each transfer to finish before dispatching the next trigger, so previously started downloads may remain active while later triggers are clicked.

```text
Resolve all trigger XPaths
    ↓
Arm one download batch
    ↓
Trusted click A
Trusted click B
Trusted click C
    ↓
Correlate downloadWillBegin events
    ↓
Wait for every accepted downloadEnd
    ↓
Return one batch result
```

The wrapper drains pending events between trigger clicks. If a click has an ambiguous or failed outcome, that trigger is not replayed and later triggers are not blindly dispatched.

* **triggerXpaths** (Variant): One XPath String, a Variant array, or a `Collection` of non-empty XPath strings.
* **searchTimeoutMs** (Long): Maximum time to locate each trigger element (Default: 10000 ms).
* **timeoutMs** (Long): Maximum time for the batch-start stage and, separately, for the batch-completion stage (Default: 30000 ms).
* **contextId** (String): Optional owner tab, popup, or iframe browsing context.

```VBA
Dim result As Dictionary

' Single download
Set result = bidi.ExecuteDownloads( _
                 "//button[@id='download-report']", _
                 searchTimeoutMs:=5000, _
                 timeoutMs:=30000)
```

```VBA
Dim result As Dictionary

' Multiple independent download triggers
Set result = bidi.ExecuteDownloads( _
                 Array( _
                     "//*[@id='download-a']", _
                     "//*[@id='download-b']", _
                     "//*[@id='download-c']"), _
                 searchTimeoutMs:=5000, _
                 timeoutMs:=30000)
```

With `searchShadow:=True`, the outer `Array` still means a list of triggers. To narrow one trigger with a scope chain, pass a nested `Array`:

```VBA
' One trigger inside Shadow DOM, narrowed by its host
Set result = bidi.ExecuteDownloads( _
                 Array(Array("//my-panel", "//a[@id='download-report']")), _
                 searchShadow:=True)
```

##### Batch result

The returned outer `Dictionary` contains:

| Key | Meaning |
| :--- | :--- |
| `status` | `complete` only when every accepted transaction reports `complete`; otherwise `failed` when one or more accepted transactions report `canceled`. |
| `expectedCount` | Number of normalized trigger XPaths supplied to the batch. |
| `dispatchCount` | Number of trusted trigger clicks actually dispatched. |
| `startedCount` | Number of accepted correlatable `downloadWillBegin` transactions. |
| `terminalCount` | Number of accepted transactions that reached `complete` or `canceled`. |
| `completeCount` | Number of accepted transactions that ended with `complete`. |
| `canceledCount` | Number of accepted transactions that ended with `canceled`. |
| `context` | Browsing context that owns the batch. |
| `asyncEventsDroppedSinceArm` | Number of relevant bounded-FIFO event drops observed since the batch was armed. |
| `downloads` | A nested `Dictionary` containing the accepted per-download transactions, keyed by correlation key. |

Each entry in `result("downloads")` contains transaction information such as:

| Key | Meaning |
| :--- | :--- |
| `correlationKey` | Internal key used to identify the accepted transaction. |
| `correlationMode` | Correlation mode used by the wrapper. |
| `context` | Browsing context associated with the transaction. |
| `downloadId` | Browser-provided download identifier when available. |
| `navigationId` | Navigation identifier used by the fallback correlation path when available. |
| `suggestedFilename` | Filename suggested when the download began. |
| `url` | Download URL reported by the browser. |
| `state` | Internal transaction state. |
| `startedSeen` | Whether the matching start event was accepted. |
| `endSeen` | Whether the matching terminal event was accepted. |
| `status` | Browser-reported terminal status, normally `complete` or `canceled`. |
| `filePath` | Browser-reported filepath from `downloadEnd`, when supplied by the browser. |

```VBA
Dim downloads As Dictionary
Dim tx As Dictionary
Dim key As Variant

Set downloads = result("downloads")

Debug.Print "Batch status: " & result("status")
Debug.Print "Complete: " & result("completeCount")
Debug.Print "Canceled: " & result("canceledCount")

For Each key In downloads.Keys
    Set tx = downloads(key)

    Debug.Print "File: " & tx("suggestedFilename")
    Debug.Print "Status: " & tx("status")
    Debug.Print "Correlation: " & tx("correlationMode")
    Debug.Print "Path: " & tx("filePath")
Next key
```

##### Download correlation

Each accepted `browsingContext.downloadWillBegin` is correlated with its matching `browsingContext.downloadEnd`.

The wrapper prefers the browser-provided download identifier when it is usable. If it is not available, correlation falls back to the owner browsing context plus navigation identifier.

```text
Preferred:
download ID

Fallback:
context + navigation
```

Events from another browsing context do not become transactions in the active batch.

This is important for Chromium-based browsers that may omit the `download` field while still providing a usable `navigation` identifier. `correlationMode` and the Discovery Log expose the path used for each transaction.

##### Batch waiting and terminal semantics

The wait has two bounded stages:

1. **Batch-start stage:** waits until the expected number of correlatable `downloadWillBegin` transactions has been accepted.
2. **Batch-completion stage:** waits until every accepted transaction has reached `complete` or `canceled`.

The same public `timeoutMs` value is used for both stages, and the completion timer starts when the expected start set has been accepted.

A browser-reported `canceled` status is a normal terminal transaction outcome. The wrapper does not infer why the browser canceled the download. If one or more accepted transactions are canceled, the outer batch returns `status="failed"` together with the individual transaction results.

##### Structural safety checks

Conditions that make the batch structurally unreliable raise an error instead of returning an ordinary failed result.

These include:

* **DownloadBatchStartTimeout:** fewer correlatable starts than expected were accepted within `timeoutMs`.
* **DownloadBatchCompletionTimeout:** not all accepted transactions reached `complete` or `canceled` within `timeoutMs`.
* **DownloadBatchCountMismatch:** more correlatable downloads started than the number of supplied triggers.
* **DownloadBatchFilenameCollision:** multiple transactions in the same batch reported the same non-empty `suggestedFilename`.
* Relevant asynchronous event loss after the batch was armed.
* Trigger-click or protocol failures that leave the side effect ambiguous.

The trigger clicks are not replayed after these failures.

A same-filename collision is treated as structural because multiple browser transactions can target the same destination path and overwrite an earlier artifact. Once such a collision is observed between trigger dispatches, remaining triggers are not dispatched.

##### Browser-reported filepath

`filePath` is browser-reported information. `ExecuteDownloads` does **not** treat it as proof that the file currently exists on disk, has a particular size or hash, or will never be renamed, overwritten, or removed by another process.

Perform a separate filesystem check when business logic requires those guarantees.

The returned `filePath` is the full path. In the Discovery Log, `[DOWNLOAD-END]` and `[DOWNLOAD-BATCH-END-MATCHED]` show only the file name, so a log can be shared without revealing local folders.

#### SetDownloadFolder(folderPath)

Sets the global browser download destination for the current browser session using WebDriver BiDi `browser.setDownloadBehavior`.

The folder must already exist. The wrapper resolves and validates the path at the public API boundary before applying the browser-side setting.

```VBA
Dim downloadFolder As String
Dim fso As New FileSystemObject

downloadFolder = driver.ResolvePath(".\downloads", False)
If Not fso.FolderExists(downloadFolder) Then fso.CreateFolder downloadFolder

bidi.SetDownloadFolder downloadFolder
```

The setting is browser-side state and can outlive a particular WebSocket wrapper connection if it is not cleared.

#### SetDownloadDenied

Globally denies downloads for the current browser session.

```VBA
bidi.SetDownloadDenied

Dim deniedResult As Dictionary
Set deniedResult = bidi.ExecuteDownloads( _
                         "//button[@id='download-report']")

Debug.Print deniedResult("status")          ' failed
Debug.Print deniedResult("canceledCount")   ' 1
```

The nested transaction reports browser terminal status `canceled`. The wrapper does not infer whether cancellation was caused by this setting, browser policy, user action, security software, or another reason.

#### ClearDownloadBehavior

Clears the wrapper-owned global download behavior override and restores the browser/default download policy.

```VBA
bidi.ClearDownloadBehavior
```

Because `browser.setDownloadBehavior` is browser-side state, explicitly clearing it is recommended when the override is no longer needed. `BiDiCommandWrapper.Shutdown` also performs a best-effort clear before disconnecting when this wrapper has changed the download behavior.

These convenience methods expose the validated global download behavior. More narrowly scoped `userContexts` behavior is not exposed.


### 4. Information Retrieval

The following read-only methods locate the first element matching the XPath and return information from that element. They do not trigger post-action SPA synchronization because they do not change browser state. They always use the first match in document order; `PreferVisibleMatch` does not apply to them.

All four methods accept:

* **xpath** (String): XPath used to identify the first matching element.
* **searchTimeoutMs** (Long): Maximum time to wait for the element (Default: 10000 ms). Specify `0` for a single immediate lookup.
* **contextId** (String): Optional target tab or iframe context.
* **searchShadow** (Boolean): Also search inside Shadow DOM (Default: False).
* **requireUnlocker** (Boolean): With `searchShadow:=True`, fail immediately when the Global Shadow DOM Unlocker is not registered (Default: False).

If the target element is not found within the search timeout, an error is raised instead of returning an ambiguous empty value.

#### ExecuteGetText(xpath, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns normalized `textContent` from the element. Consecutive spaces, line breaks, tabs, and non-breaking spaces are collapsed into a single space, and leading/trailing whitespace is removed.

An existing element with no text returns an empty string.

```VBA
Dim providerName As String

providerName = bidi.ExecuteGetText( _
    "//h2[@class='provider-name']")

Debug.Print providerName
```

#### ExecuteGetAttribute(xpath, attributeName, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns the result of the DOM method `getAttribute(attributeName)`.

The return type is `Variant` so that the method can distinguish between:

* `Null`: The attribute does not exist.
* `""`: The attribute exists but its value is empty.
* A string value: The attribute exists and contains that value.

```VBA
Dim hrefValue As Variant

hrefValue = bidi.ExecuteGetAttribute( _
    "//a[@id='provider-details']", _
    "href")

If IsNull(hrefValue) Then
    Debug.Print "The href attribute does not exist."
Else
    Debug.Print CStr(hrefValue)
End If
```

Because this method reads the HTML attribute, values such as `href` may remain relative. Use `ExecuteGetProperty` when the resolved DOM property is required.

#### ExecuteGetProperty(xpath, propertyName, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns a scalar DOM property from the element. Supported result types are `String`, `Boolean`, numeric values, and `Null`.

This is useful for live state that may differ from the original HTML attribute, such as an input's current `value`, a checkbox's `checked` state, or a select element's `selectedIndex`.

```VBA
Dim currentValue As Variant
Dim isChecked As Variant

currentValue = bidi.ExecuteGetProperty( _
    "//input[@id='search-box']", _
    "value")

isChecked = bidi.ExecuteGetProperty( _
    "//input[@id='include-closed']", _
    "checked")
```

An undefined property, or a property whose value is an object or function, raises an error rather than returning an unsupported representation.

#### ExecuteGetOuterHtml(xpath, [searchTimeoutMs], [contextId], [searchShadow], [requireUnlocker])

Returns the complete `outerHTML` of the element, including the element's own start tag, attributes, descendants, and end tag.

```VBA
Dim cardHtml As String

cardHtml = bidi.ExecuteGetOuterHtml( _
    "//article[@data-provider-id='123']")

Debug.Print cardHtml
```

This method is useful for diagnostics, saving a structural snapshot, and examining dynamically generated markup.

### 5. Special/Hierarchical Operation (Shadow DOM, iframe & popup/window)

#### Shadow DOM Support

Shadow DOM is not handled by separate methods. Add **`searchShadow:=True`** to the ordinary method, and the same XPath is evaluated in the document and in every nested ShadowRoot, so you do not need to know how deeply the target is encapsulated. Operation, timeout, synchronization, context, and result semantics are exactly those of the ordinary method; only **element resolution** changes.

```VBA
' Without searchShadow: document only (default, unchanged behavior)
bidi.ExecuteClick "//*[@id='utility-sign-in']//button"

' With searchShadow: document and every nested ShadowRoot
bidi.ExecuteClick "//*[@id='utility-sign-in']//button", searchShadow:=True
```

The parameter is available on every API that takes an element XPath:

| Group | APIs |
| :--- | :--- |
| Element operation | `ExecuteClick`, `ExecuteInputValue`, `ExecuteElementAction`, `ExecuteSelectValue`, `ExecuteSetFiles`, `ExecuteSetFileSelectionViaDialog`, `ExecuteWizSelectDropdown` |
| Information retrieval | `ExecuteGetText`, `ExecuteGetAttribute`, `ExecuteGetProperty`, `ExecuteGetOuterHtml`, `ExecuteIsElementVisible` |
| Capture transactions | `ExecuteDownloads`, `ExecuteOpenNewContext` |
| AutoClicker | `ExecuteRegisterAutoClicker`, `ExecuteUnregisterAutoClicker`, `GetAutoClickerScriptId` |
| SPA synchronization | `ArmContentSignal`, `ArmVisibilitySignal` |

`ArmNetworkSignal` has no such parameter, because network-response matching is independent of DOM encapsulation.

> **Migrating from v6.3:** replace `ExecuteShadowClick xpath` with `ExecuteClick xpath, searchShadow:=True`, and likewise for the other `ExecuteShadow*` methods. `ExecuteShadowElementAction` becomes `ExecuteElementAction ..., searchShadow:=True`.

##### Why the default stays document-only

The default (`searchShadow:=False`) uses the standard WebDriver BiDi `browsingContext.locateNodes`. A Shadow search walks every ShadowRoot on the page while it is waiting for the element to appear, which costs more on heavy pages, and it may match an element inside a web component that you did not intend to target. Use `searchShadow:=True` only for targets that are actually inside Shadow DOM.

##### How the target is resolved

One `script.callFunction` walks the document and every ShadowRoot recursively. Inside each root, the browser's native XPath engine evaluates the XPath, so predicates such as `text()`, `normalize-space()`, `contains()`, and attribute tests behave exactly as they do in the normal DOM.

```VBA
' Deep search across Shadow DOM with a single XPath.
' No Shadow-host path is required when the target can be identified directly.
bidi.ExecuteClick "//*[@id='utility-sign-in']//button", searchShadow:=True

' Text predicates work inside each root as usual
bidi.ExecuteClick "//button[normalize-space()='Sign in']", searchShadow:=True
```

An array narrows the search in stages. Each XPath is deep-searched within the current scope; when the matched element has a ShadowRoot, the next XPath starts from that ShadowRoot, otherwise from the element itself. An array is accepted only with `searchShadow:=True`.

```VBA
bidi.ExecuteClick Array( _
    "//settings-ui", _
    "//settings-main", _
    "//*[@id='confirm-button']"), searchShadow:=True
```

Capture transactions (`ExecuteDownloads`, `ExecuteOpenNewContext`, `ExecuteSetFileSelectionViaDialog`) click their trigger with a native pointer action when it is topmost at its center; this also works inside Shadow DOM (verified on Edge). When the trigger is covered, `ExecuteOpenNewContext` and `ExecuteSetFileSelectionViaDialog` raise `TrustedClickRequired`, and `ExecuteDownloads` falls back to a JavaScript click.

##### Rules and known limits

* **One location path starting with `/`:** Expressions starting with `(` (for example `(//button)[2]`) and top-level unions (`|`) are rejected before the search starts. XPath syntax errors also fail immediately rather than being retried until the timeout. A CSS selector passed by mistake is rejected by the same check. These rules apply only with `searchShadow:=True`; without it, any XPath accepted by the browser can be used.
* **Search order:** Each root is searched before the roots nested inside it. Readers use the first match in this order; actions use the first visible match in this order, checked only at the last step of an array. When the same XPath matches in several roots, use an array to restrict the search to the intended host.
* **One tree per evaluation:** Each XPath is evaluated within a single tree. `ancestor::` stops at the ShadowRoot boundary, and string values (`.` and `text()`) do not include text assigned to the element through `<slot>`. When a label is slotted from the light DOM, match it on the host side instead.
* **Element nodes only:** An XPath that selects a text node (for example `//button/text()`) is reported as not found.
* **iframes are separate:** The search does not enter iframes. Obtain the frame's `contextId` with `GetIframeContextIdByUrl` and pass it together with `searchShadow:=True`.

##### Closed ShadowRoots and the Global Shadow DOM Unlocker

`ConnectTo` installs the **Global Shadow DOM Unlocker** on a best-effort basis. For ShadowRoots created after the unlocker is installed, calls to `attachShadow({mode:'closed'})` are exposed as open roots so that the Shadow search can reach them.

The unlocker applies only to documents created after `ConnectTo`. A ShadowRoot that was already created as closed before the unlocker became active cannot be retroactively opened; reload the page after connecting. Pass `requireUnlocker:=True` (together with `searchShadow:=True`) to make the call fail immediately when the unlocker is not registered.

The unlocker is browser-session-side state. During shutdown the wrapper removes or contains its preload registration and disables/restores the active hook on a best-effort basis so that a later connection does not inherit an uncontrolled old Shadow hook.

##### Checking browser support

`ProbeShadowXPathSupport` temporarily attaches a test host to the current page, checks how the browser evaluates XPath around a ShadowRoot, removes the host, and returns a JSON string. The approach requires `parentStepIntoShadowRoot` to be `"ok"`; this was verified on Edge 154.

```VBA
Debug.Print bidi.ProbeShadowXPathSupport()
```

> **In short:** use the normal DOM documentation for what an operation does, and use this section only for how its Shadow DOM target is resolved.

#### GetIframeContextIdByUrl(partialUrl, [timeoutMs])

Identifies an iframe by a part of its URL and obtains an operation ID (`contextId`). By passing this ID to the `contextId` argument of any other method, you can operate directly within that frame.

```VBA
Dim conID As String
conID = bidi.GetIframeContextIdByUrl("login_frame")

' Click an element inside the frame by specifying the ID
bidi.ExecuteClick "//button[@id='submit']", , , , , conID
```

#### ExecuteFindWindowContextId(matchType, matchValue, [timeoutMs], [waitForComplete])

Finds a popup, new tab, or separate top-level window and returns its `contextId`. The target can be identified by a partial URL or by a partial document title.

* **matchType** (`BiDiMatchBy`): Use `MatchByUrl` to search by URL or `MatchByTitle` to search by document title.
* **matchValue** (String): Substring expected in the target URL or title.
* **timeoutMs** (Long): Maximum time to search for the target context (Default: 5000 ms).
* **waitForComplete** (Boolean): When `True`, the method also waits until the target document reaches `document.readyState = "complete"` (Default: `True`).

The method repeatedly obtains the current browsing-context tree until a matching top-level context appears. Therefore, an external fixed delay such as `Sleep` is normally unnecessary before calling it.

```VBA
Dim popupContextId As String

' Open the popup from the current context
bidi.ExecuteClick "//button[@id='open-popup']"

' Obtain the popup Context ID by title
popupContextId = bidi.ExecuteFindWindowContextId( _
                        MatchByTitle, _
                        "Popup Test")

' Operate elements inside the popup
bidi.ExecuteInputValue _
        "//input[@id='popup-input']", _
        "popup-ok", _
        contextId:=popupContextId

bidi.ExecuteClick _
        "//button[@id='popup-button']", _
        contextId:=popupContextId

' Close only the popup
bidi.ExecuteCloseContext popupContextId
```

Use `MatchByUrl` instead of `MatchByTitle` when the popup is more reliably identified by its URL. For SPA popups, `document.readyState = "complete"` does not necessarily mean that all asynchronous rendering has finished, so a target-element or SPA-specific wait may still be required after obtaining the Context ID.

> **Print preview:** The print preview opened by `window.print()` (`edge://print/`) does not appear in the BiDi browsing-context tree, so this method cannot find it (observed on Edge 154, 2026-10-03). The preview is visible to classic WebDriver as a second window handle; operate the print dialog through classic SeleniumVBA.

#### ExecuteOpenNewContext(triggerXPath, [searchTimeoutMs], [timeoutMs], [ownerContextId])

Captures the **new top-level browsing context caused by one specific trigger click**. This is different from `ExecuteFindWindowContextId`, which searches the current context tree by URL or title after a popup or window already exists.

The operation is intentionally transaction-like:

1. Resolves `triggerXPath` before opening the capture boundary.
2. Snapshots the current top-level browsing contexts and records the owner context.
3. Arms observation for `browsingContext.contextCreated`.
4. Performs one trusted click on the trigger.
5. Accepts a newly created top-level context when it can be correlated with the owner.
6. Returns the captured context metadata without automatically changing the wrapper's pinned main context.

When `originalOpener` is present in the BiDi event, it must be the armed owner context or another frame in the owner's tab. The second case covers pages where a button in one frame opens the window through a script in a sibling frame (seen on the Japan Customs trade statistics search). The result's `openerScope` tells which case matched. A context opened by another tab is ignored. When `originalOpener` is unavailable, the wrapper falls back to a baseline-difference strategy and accepts only a top-level context that did not exist before the trigger.

```VBA
Dim opened As Dictionary
Dim newContextId As String

Set opened = bidi.ExecuteOpenNewContext( _
                 "//*[@id='open-window']", _
                 searchTimeoutMs:=5000, _
                 timeoutMs:=10000)

newContextId = CStr(opened("context"))

Debug.Print "Context: " & newContextId
Debug.Print "Kind: " & CStr(opened("kind"))
Debug.Print "Correlation: " & CStr(opened("correlation"))
Debug.Print "Original opener: " & CStr(opened("originalOpener"))
Debug.Print "Opener scope: " & CStr(opened("openerScope"))
```

* **triggerXPath** (String): XPath of the element that opens the new tab or window.
* **searchTimeoutMs** (Long): Maximum time to resolve the trigger element (Default: 10000 ms).
* **timeoutMs** (Long): Maximum time to capture the new top-level context after the trigger is clicked (Default: 10000 ms).
* **ownerContextId** (String): Optional context that owns the trigger. When omitted, the wrapper resolves the current target context. Pass the frame's context ID when the trigger is inside a frame.

The returned `Dictionary` contains:

| Key | Meaning |
| :--- | :--- |
| `context` | Captured top-level browsing context ID. |
| `url` | URL reported by the `contextCreated` event. |
| `originalOpener` | Browser-reported opener context ID, when available. |
| `clientWindow` | Browser-reported client-window ID of the captured context, when available. |
| `ownerContext` | Context ID that owned the trigger. |
| `ownerClientWindow` | Client-window ID of the owner, when available. |
| `correlation` | Correlation mode: `originalOpener` or `baseline-diff`. |
| `candidateCount` | Number of matching new top-level candidates observed for the single trigger. |
| `foreignIgnored` | Number of new contexts ignored because their opener was neither the owner nor another frame in the owner's tab. |
| `openerScope` | `owner` when the opener is the owner context, `same-tab` when it is another frame in the owner's tab, empty when `originalOpener` was not used. |
| `kind` | `tab`, `window`, or `unknown`. When both client-window IDs are available, equal IDs mean `tab`; different IDs mean `window`. |

The method follows an **exactly-one-trigger / exactly-one-new-context** contract. It does not replay the trigger after an ambiguous failure. If multiple matching top-level contexts appear, lifecycle events are lost after the arm boundary, or the captured context is destroyed before capture completes, the wrapper raises an error instead of guessing which context should be returned.

To operate the captured tab or window, pass `context` as `contextId` to element actions and readers. If that tab answers only through its window realm, the wrapper switches to it on the first action (see *Tabs that answer only through their window realm* in [Basic Rules](#-basic-rules)).

#### Main-context pinning: SetMainContextId / GetMainContextId

Opening or capturing another top-level context does **not** silently make it the wrapper's main context. Use `SetMainContextId` when subsequent calls that omit `contextId` should operate against a different top-level context.

```VBA
Dim originalContext As String
Dim opened As Dictionary
Dim newWindowContext As String

originalContext = bidi.GetMainContextId()

Set opened = bidi.ExecuteOpenNewContext( _
                 "//*[@id='open-window']")

newWindowContext = CStr(opened("context"))

' Operate explicitly without changing the main context.
Debug.Print bidi.ExecuteGetTitleByContextId(newWindowContext)

' Pin the new window only when that is intentionally desired.
bidi.SetMainContextId newWindowContext
Debug.Print "Pinned main: " & bidi.GetMainContextId()

' Restore the original owner before closing the new window.
bidi.SetMainContextId originalContext
bidi.ExecuteCloseContext newWindowContext
```

`SetMainContextId` validates the current browsing-context tree and accepts only an existing **top-level** context. An iframe/child context cannot be pinned as the main context.

The wrapper also tracks destruction of the pinned main context. If that context disappears, `GetMainContextId` reports the lost-main-context condition and requires an explicit `SetMainContextId` to a surviving top-level context rather than silently choosing another tab or window. This avoids accidental retargeting when multiple top-level contexts exist.

#### ExecuteGetTitleByContextId(contextId)

Returns the `document.title` of the explicitly specified browsing context. It is useful for inspecting a captured tab or window without changing the wrapper's main-context pin.

```VBA
Debug.Print bidi.ExecuteGetTitleByContextId(newContextId)
```

#### ExecuteCloseContext(contextId)

Closes the specified browsing context through `browsingContext.close`.

```VBA
bidi.ExecuteCloseContext newContextId
```

If the closed context is the currently pinned main context, the wrapper clears that binding. When other top-level contexts remain, explicitly select the intended survivor with `SetMainContextId`.

> **Choosing between the two window APIs:** Use `ExecuteFindWindowContextId` when you need to locate an existing top-level context by URL or title. Use `ExecuteOpenNewContext` when one known click is expected to create exactly one new tab or window and you want that creation to be correlated with the triggering context.

### 6. SPA Synchronization Signals

Ordinary SPA synchronization waits until network activity and DOM changes become quiet. However, some sites temporarily appear quiet before delayed rendering begins. This interval is called the **settle-to-render gap**.

The following three methods add explicit completion evidence to the next SPA synchronization wait.

| API | Completion Evidence | Trigger Type |
| :--- | :--- | :--- |
| `ArmContentSignal(xpath, [includeAttributes], [contextId], [searchShadow], [requireUnlocker])` | An existing element's subtree is rewritten | Edge |
| `ArmNetworkSignal(pattern, [contextId], [allowContextless], [requestMethod])` | A matching API response arrives | Event |
| `ArmVisibilitySignal(xpath, [contextId], [searchShadow], [requireUnlocker])` | A new or hidden element becomes visible | Level, latched |

When a signal is detected, the DOM-quiet timer is reset. The wrapper then observes a complete `minStableMs` quiet period after the signal. This prevents the wait from ending during the settle-to-render gap without requiring a larger fixed wait threshold.

Signals are one-shot. They are consumed when the next SPA-idle wait ends, regardless of whether the operation succeeds or times out. No separate signal timeout is added; the operation's existing `maxTimeoutMs` remains the single deadline.

#### ArmContentSignal(xpath, [includeAttributes], [contextId], [searchShadow], [requireUnlocker])

Monitors the subtree of an existing element and opens the completion gate when that subtree is rewritten. By default, child-list and character-data changes count; set `includeAttributes:=True` when attribute changes should also satisfy the signal. `contextId` can explicitly bind the signal to a tab or frame.

This is suitable for existing tables, lists, grids, or result containers whose contents are replaced after an operation.

```VBA
' Evidence: the existing table body is rewritten
bidi.ArmContentSignal "//*[@id='table-body']"

' The signal applies to this click's synchronization wait
bidi.ExecuteClick yearTabXPath
```

The target element must already exist when the signal is armed. A missing target or invalid XPath raises an error immediately instead of silently degrading to an ungated wait.

With `searchShadow:=True`, the target can be inside Shadow DOM, and rewrites inside ShadowRoots nested within the target (for example, rows rendered by web components) also count. One case is not detected: a ShadowRoot attached later to an element that is already inside the target, when nothing else changes in the observed area afterwards. Without `searchShadow`, rewrites inside such nested ShadowRoots are not observed.

```VBA
' Evidence: a results container inside Shadow DOM is rewritten
bidi.ArmContentSignal "//*[@id='result-list']", searchShadow:=True
bidi.ExecuteClick searchButtonXPath
```

#### ArmNetworkSignal(pattern, [contextId], [allowContextless], [requestMethod])

Opens the completion gate when a matching API response is received through the WebDriver BiDi `network.responseCompleted` event. `contextId` can explicitly bind the signal to the intended tab or frame.

A response that reached the wrapper before the arm does not count (`[SPA-SIGNAL-STALE-SKIP]`), even if it is processed later. OPTIONS responses (CORS preflights) do not count unless `requestMethod:="OPTIONS"` is given (`[SPA-SIGNAL-METHOD-SKIP]`). A response to a request started before the arm can still count when it completes after the arm, so a hit does not prove that the action caused the response.

The pattern uses the same notation as `AddIdleIgnoreNetworkPattern`. Matching is performed before Discovery Log or recorder filtering, so a filtered response can still be used as completion evidence.

```VBA
' Evidence: the API response responsible for loading the results has arrived
bidi.ArmNetworkSignal "rpcids=BVAT3"

bidi.ExecuteClick searchButtonXPath
```

This method is useful when a specific API response provides clearer completion evidence than general network-idle detection.

* **pattern** (String): URL pattern of the response to wait for. An empty pattern raises an error.
* **contextId** (String): Optional tab or frame context that owns the signal. Only responses whose browsing context matches it exactly can satisfy the signal; responses from other tabs or frames are rejected (`[SPA-SIGNAL-CTX-MISS]`).
* **allowContextless** (Boolean): Also accept matching responses that carry no browsing context, typically requests issued by a Web Worker (Default: False). Such a hit cannot be attributed to the owner tab, so the log marks it `ctx=(empty) | contextlessOptIn=true | attribution=unverified`. Enable it only when the Discovery Log shows the completion response with `ctx=(empty)`.
* **requestMethod** (String): Accept only responses to this HTTP method, for example `"POST"` (Default: any method except OPTIONS). The `[SPA-SIGNAL-HIT]` line shows `method=`.

```VBA
' Evidence: the results API, fetched by a Web Worker, has arrived
bidi.ArmNetworkSignal "/api/search", allowContextless:=True
bidi.ExecuteClick searchButtonXPath
```

##### Arming before navigation

`ArmNetworkSignal` can be armed before `ExecuteNavigateAndGetStatus`. The post-navigation wait consumes it like an action wait, so the navigation does not settle until the matching response has arrived. This is useful when the content API of a page arrives late, after the URL has become stable.

```VBA
' Evidence: the initial product list has been loaded
bidi.ArmNetworkSignal "api.practicesoftwaretesting.com/products"
bidi.ExecuteNavigateAndGetStatus "https://practicesoftwaretesting.com/"
```

The network signal is held on the VBA side and bound to the browsing-context ID, which survives navigation. `ArmContentSignal` and `ArmVisibilitySignal` cannot be used this way: their observers live in the page and are destroyed by navigation (`[SPA-SIGNAL-LOST]`).

Verified on the Practice Software Testing demo site with a negative control: a pattern that never occurs made the post-navigation wait end `TIMEOUT` with `signal=net:miss` at `maxTimeoutMs`, although the page had been quiet for several seconds. When the matching response arrives before `[SPA-WAIT-BEGIN]`, the gate is already open at the start and the wait behaves like an ungated wait; use the Discovery Log to decide whether a pre-navigation arm adds anything for the target page.

Because the post-navigation wait does not raise on TIMEOUT, a mistyped pattern costs the full `maxTimeoutMs` and the procedure then continues. Confirm `[SPA-SIGNAL-HIT]` in the Discovery Log when introducing a pre-navigation arm.

#### ArmVisibilitySignal(xpath, [contextId], [searchShadow], [requireUnlocker])

Opens the completion gate when an element matching the XPath becomes visible. `contextId` can explicitly bind the signal to the intended tab or frame.

This is suitable for result panels, completion messages, dialogs, buttons, and other controls that appear after an asynchronous operation.

```VBA
' Evidence: the results panel becomes visible
bidi.ArmVisibilitySignal "//*[@id='search-results']"

bidi.ExecuteClick searchButtonXPath
```

The target must not already be visible when the signal is armed. An already-visible target or invalid XPath raises an error immediately, preventing old page state from being treated as evidence for the next operation.

With `searchShadow:=True`, the target can be inside Shadow DOM. Until the target becomes visible, every check walks all ShadowRoots on the page, so use it only when the target is actually inside Shadow DOM.

#### Combining Multiple Signals

Multiple signal types can be armed together. They are combined with **AND semantics**, meaning that all armed signals must be detected before the SPA synchronization wait can complete.

```VBA
' Require both the API response and the resulting visible panel
bidi.ArmNetworkSignal "GetShoppingResults"
bidi.ArmVisibilitySignal "//*[@id='flight-results']"

bidi.ExecuteClick searchButtonXPath
```

This is useful when both server-side completion and browser-side rendering must be confirmed.

#### DisarmSignal

Clears all currently armed signals.

```VBA
bidi.DisarmSignal
```

#### Signal Diagnostics

Signal activity is recorded in the diagnostic timeline.

```text
[SPA-SIGNAL-ARM]
[SPA-SIGNAL-HIT]
[SPA-SIGNAL-ARM-FAIL]
[SPA-SIGNAL-STALE-SKIP]
[SPA-SIGNAL-METHOD-SKIP]
[SPA-SIGNAL-LOST]
[SPA-SIGNAL-DISARM]
```

`[SPA-SIGNAL-ARM]` names the target as `xpath=...`, or as `shadowXPath=[...]` for a Shadow arm.

The `[SPA-WAIT-BEGIN]` and `[SPA-WAIT-END]` lines also include signal status.

```text
signal=net:hit,dom:miss
```

The `quietAtHit=` value shows how much apparent quiet time was discarded when the signal reset the DOM-quiet timer. These records help determine whether the selected signal is appropriate for the target SPA operation.

### 7. Management, Debugging, & AI Collaboration

During SPA synchronization, continuously changing DOM regions or recurring background requests can prevent the page from being judged idle even after the main operation has completed.

The Ignore functions remove such noise from SPA-idle detection without stopping the underlying page activity.

* **Ignore**: The DOM mutation or network request still occurs, but it is excluded from SPA-idle detection.
* **Block**: The matching network request itself is stopped at the browser level.

When it is unclear whether a request is required by the page, Ignore is the safer first choice. Block should be used only for resources that have been confirmed unnecessary.

#### AddIdleIgnoreSelector(cssSelector)

Excludes DOM mutations inside elements matching the specified CSS selector from SPA-idle detection.

This is suitable for clocks, animations, carousels, live status displays, and other regions that continue to update independently of the operation being automated.

* **cssSelector** (String): CSS selector identifying a DOM region to exclude from SPA-idle monitoring.

```VBA
' Ignore a clock that updates continuously
bidi.AddIdleIgnoreSelector ".live-clock"

' Ignore an animation region unrelated to operation completion
bidi.AddIdleIgnoreSelector "#animation-container"
```

This setting does not stop DOM updates. The target region continues to change normally, but those mutations no longer reset the SPA quiet timer.

#### AddIdleIgnoreNetworkPattern(urlPattern)

Excludes network requests whose URLs contain the specified pattern from SPA-idle detection.

This is suitable for telemetry, analytics, periodic status checks, and other background traffic that is unrelated to completion of the current browser operation.

* **urlPattern** (String): URL substring to exclude from SPA-idle monitoring. The pattern is matched against the URL that page code passed to `fetch()` / `XMLHttpRequest.open()`, which is often relative for same-origin requests; omit the host in that case (for example `"/search?tbm=map"`). `*` can be used as a wildcard.

```VBA
' Ignore telemetry traffic during SPA synchronization
bidi.AddIdleIgnoreNetworkPattern "generate_204"
bidi.AddIdleIgnoreNetworkPattern "/log?"

' Ignore a periodic heartbeat endpoint
bidi.AddIdleIgnoreNetworkPattern "/heartbeat"
```

The matching request is not blocked. Communication between the browser and server continues normally, while only its effect on SPA-idle detection is removed.

`ArmNetworkSignal` matching occurs before the Ignore filter is applied. Therefore, the same response can be ignored during ordinary idle detection while still being used as explicit completion evidence for a specific operation.

```VBA
' Ignore this response during ordinary SPA-idle detection
bidi.AddIdleIgnoreNetworkPattern "GetShoppingResults"

' Use the same response as explicit completion evidence for the next operation
bidi.ArmNetworkSignal "GetShoppingResults"
bidi.ExecuteClick searchButtonXPath
```

#### ExecuteEnableResourceBlocking(patterns)

Blocks images, ads, tracking communications, etc., at the browser level. By eliminating unnecessary communication, execution speed is dramatically improved.

```VBA
' Accelerate by blocking images and ad domains
Dim blockList

blockList = Array( _
    "*.png", _
    "*.jpg", _
    "*google-analytics.com*", _
    "*doubleclick*" _
)

bidi.ExecuteEnableResourceBlocking blockList
```

#### ExecuteWebExtensionInstall(extensionPath)

Installs a Chrome extension from the specified path into the current browser session. This allows for dynamic integration of ad blockers, security enhancements, or specific business auxiliary tools within the automation process.

* **extensionPath** (String): The extension's version folder that directly contains `manifest.json`. The folder name changes when Chrome updates the extension; `Main01` picks the newest one automatically.

```VBA
' Current Chrome needs no extra startup flags (older builds may need
' --remote-debugging-pipe and --enable-unsafe-extension-debugging)

' Dynamically install a Chrome extension
bidi.ExecuteWebExtensionInstall _
    Environ("LOCALAPPDATA") & _
    "\Google\Chrome\User Data\Default\Extensions\" & _
    "aapbdbdomjkkjkaonfhkkikfgjllcleb\2.0.16_0"
```

#### AllowUiPump

Controls whether guarded Office `DoEvents` calls are allowed while the communicator is waiting for a connection or for a matching command response.

The default is `False`, preserving non-reentrant command-correlation behavior. With the default setting, a long synchronous command can leave Excel temporarily unresponsive while VBA owns the correlation wait. The browser-side operation timeout can be configured up to 600000 ms, and the communicator's command-correlation ceiling is 605000 ms (600 seconds plus a 5-second response margin).

Set `AllowUiPump = True` only when keeping the Office UI responsive during long command waits is more important than preserving the non-reentrant wait model. Enabling it allows worksheet events, ActiveX handlers, `OnTime`, and other VBA callbacks to run while a command is in progress; nested operations may therefore be rejected by the wrapper/communicator re-entry guards.

```VBA
' Default: non-pumping correlation waits
Debug.Print bidi.AllowUiPump   ' False

' Opt in when UI responsiveness is required during long waits
bidi.AllowUiPump = True
```

This setting applies to guarded connection/command waits. Short Discovery Log recording through `RecordEventsForSeconds` retains its own UI-yield behavior.

#### StartDiscoveryLog([excludeImagesAndCss], [captureUserActions], [capturePopupActions])

Records events occurring inside the browser in an "AI-decipherable format." By feeding the saved logs to Gemini or ChatGPT, you can achieve "AI-Ready" debugging where error causes and suitable synchronization conditions can be analyzed.

The Discovery Log records network responses, DOM changes, suppressed background noise, SPA stability margins, and signal activity. This makes it easier to determine:

* Which API responses should be monitored with `ArmNetworkSignal`
* Which containers should be monitored with `ArmContentSignal`
* Which elements are suitable for `ArmVisibilitySignal`
* Which background communications should be ignored
* Which resources may be safely blocked
* Whether the current wait thresholds are appropriate
* Which element an action chose when its XPath matched several (`[LOCATE-PREFER-VISIBLE]`), and why a trusted click fell back (`[TRUSTED-HITTEST]`)
* Which URL the run started from (`[NAV-TARGET]`), and whether a delay was spent on context recovery (`[RECOVERY]`)
* Which actions started a file download, and whether the browser reported it complete (`[DOWNLOAD-WILL-BEGIN]` / `[DOWNLOAD-END]`)

The log does not record the text typed into fields. When giving a log to an AI, also tell it what you typed; the log's analysis request tells the AI to ask for values it cannot find.

```VBA
' Start log recording (excluding noisy image/CSS logs)
bidi.StartDiscoveryLog excludeImagesAndCss:=True

' (Execute operations...)
```

Recording continues until `StopAndSaveDiscoveryLog` is called.

* **excludeImagesAndCss** (Boolean): Leave common image/CSS entries out of the log (Default: True). It filters log entries only and does not block the resources.
* **captureUserActions** (Boolean): Record the elements operated by hand (Default: False). See below.
* **capturePopupActions** (Boolean): Also record actions in popups and new tabs opened from the recorded page (Default: True). It takes effect only with `captureUserActions:=True`; pass `False` to record the recorded tab and its frames only. See [Recording popups and new tabs](#recording-popups-and-new-tabs).

##### Recording the elements you operate

With `captureUserActions:=True`, the wrapper installs a small listener script in the page and in every frame under it, before the page loads. Each `pointerdown`, `click`, `focusin`, and `change` you make is written to the log as a `[USER-ACTION]` line:

```
[5.35s] [USER-ACTION] realm=... | seq=1 | ctx=F52D85B6... | frameUrl=www.customs.go.jp/toukei/srch/jccht01j.htm | ctxUrl=www.customs.go.jp/toukei/srch/jccht00d.htm | event=pointerdown | target=<label for="la_imp"> | actionable=<label for="la_imp"> | text=輸入 | scope=document | ancestor1=<p class> | ancestor2=<div class> | ancestor3=<div id="contents"> | at=5.34s
```

A line describes the element and its context:

* The element's tag and locator attributes: `id`, `role`, `name`, `type`, `placeholder`, `title`, `for`, and `aria-*`. Of the `data-*` attributes, only `data-testid`, `data-test`, `data-qa`, `data-cy`, and a date-shaped `data-iso` keep their values; others keep only their names. Other attributes, such as `class`, keep only their names.
* The clickable ancestor, nearby ancestors, child labels, and the Shadow DOM host, when present.
* For a `<select>` change, the visible text of the chosen option (`selectedText`).
* For an element without an `id` among same-tag siblings, its position (`sibling=2/3`, counted as in the XPath `parent/button[2]`). The position is the one at the moment of the action; prefer text or attributes when they are distinctive.
* In `text=`, a non-breaking space in the page text appears as `\u00a0`. XPath `normalize-space()` does not treat it as a space; build the text with `ChrW(160)` in VBA, or match the words around it with `contains()`.
* The frame: `ctx` is the browsing context, `frameUrl` is the page's current location, and `ctxUrl` is the URL the frame was loaded from (`(pending)` until known). URLs keep only the host and path; the query and fragment are dropped.

Typed text is never recorded: a text field shows only `valueLen=` (its length). Button-type `INPUT` elements keep their displayed label. Tell the AI the text you typed.

```VBA
bidi.StartDiscoveryLog excludeImagesAndCss:=True, captureUserActions:=True
bidi.ExecuteNavigateAndGetStatus url
bidi.OpenDiscoveryStopTab               ' separate STOP tab
bidi.RecordEventsForSeconds 300         ' Operate by hand; STOP or closing the tab ends it early
bidi.CloseDiscoveryStopTab
bidi.StopAndSaveDiscoveryLog
```

`Main09` in `BiDi_Sample` does this. Keep in mind:

* A text field reports `change` when it loses focus. Switching to the STOP tab was enough in testing on Edge; if the last input is missing from the log, press Tab before clicking STOP.
* Actions in popups and new tabs opened from the recorded page are recorded too; see [Recording popups and new tabs](#recording-popups-and-new-tabs).
* `alert`, `confirm`, and `prompt` dialogs are recorded as `[USER-PROMPT-OPENED]` and `[USER-PROMPT-CLOSED]`: the dialog type, the session setting (`handler=`), and OK or Cancel (`accepted=`). Dialog text and typed text are not logged, only their lengths. With `svbaIgnore`, as in `Main09`, a dialog waits for you; with the default setting the browser closes it at once (`handler=dismiss`), and `accepted=` then shows that automatic choice. DOM sampling pauses while a dialog is open (`promptPollPauses` in `[RECORDER-QUEUE-STATS]`).
* `event=focusin` means only that an element gained focus. It also appears after a Tab key press, when focus returns to the opener after a popup closes, when a JavaScript dialog closes, and whenever the browser window or tab regains focus (then on the element that last had focus). Do not replay it alone as a click or key press.
* `actionable=(none)` means no button, link, form control, label with a control, or ARIA widget was found on the event path, for example a click on the page background. Such a line describes only the element itself, with `targetText=` when its visible text is a short label.
* The start and end of a download are recorded too; see [Recording downloads](#recording-downloads). Edge may also log `[NAV]` lines for `downloads-hub/` from its own download panel; these are not page navigations.
* A page shown again with the browser's Back button is not loaded anew, so it has no `[NAV]` lines; the log marks it with `[USER-ACTION-RESTORED]`. Replay that step with `ExecuteTraverseHistory -1`. The browser then re-sends that page's earlier actions; each is logged once and counted as `replayDropped` in `[USER-ACTION-STATS]`.
* Not recorded: drag-and-drop drops, scrolling, hover, individual key presses (Enter, Tab, Esc, arrows), and typing inside rich-text (`contenteditable`) editors. A `pointerdown` with no `[USER-ACTION-CONFIRM]` can be a drag, a scrollbar, or a text selection; do not replay it as a click.
* DOM sampling (`[SPA-ACT]`) pauses while the recorded tab navigates to another page, so a slow server does not delay the action and network lines. `navPollPauses` in `[RECORDER-QUEUE-STATS]` counts the pauses.
* URLs in a line (`href`, `src`, `frameUrl`) are resolved to absolute form and stripped of their query. They are not the page's literal attributes, so do not match them exactly with `@href='...'`; a relative `href` on the page will not match. Use an ancestor `id`, the visible text, or a distinctive part of the path instead.
* A click that the page performs itself with `element.click()` is recorded in the same form as a click you made. If one click of yours makes the page click other elements, the log shows all of them; tell the AI which clicks were yours.
* Some sites rewrite a frame in place with `document.open()`, which removes the listeners. `RecordEventsForSeconds` reattaches them about 0.3–0.5 s later and logs `[USER-ACTION-REHOOK]`. An action within that gap may be missed. The reattachment runs only inside `RecordEventsForSeconds`.
* `[USER-ACTION-STATS]` at the end of the log summarizes the counts. `rehookGone` counts frames that had already disappeared, for example after moving to another page; this is normal.
* Labels, button text, and `selectedText` may contain personal information. Review the whole log before sharing it.
* If the listener script could not be removed at the end of a previous recording, `StartDiscoveryLog` raises an error. Close the browser and start a new session with a new `BiDiCommandWrapper`.

Call `StartDiscoveryLog` before `ExecuteNavigateAndGetStatus` to include the initial page load. The log then shows whether the page keeps loading data or rendering after the load event, which helps decide whether the first action after navigation needs an explicit signal.

##### Recording popups and new tabs

With `captureUserActions:=True`, actions in a popup or a new tab opened by the recorded page are recorded as well (`capturePopupActions`, default True). The listener script is registered for every new page, and the wrapper keeps the lines only from the recorded tab, its frames, and windows whose opener is already among them. A popup opened from another popup is therefore included, while the STOP tab and tabs opened from the address bar are not. A window joins the recording with a line like this:

```text
[5.71s] [USER-ACTION-SCOPE] status=added | ctx=D113A944... | via=originalOpener | opener=7F39C24A... | url=about:blank | source=contextCreated | at=5.47s
```

* **Which window:** `opener` is the context that opened the window. `[USER-ACTION]` lines from the popup carry its `ctx`, and `[NAV]` lines from any context other than the recorded tab's top page (its frames and popups) carry `ctx=other:<first 8 characters>`, as network lines already did. When replaying, open the popup with `ExecuteOpenNewContext` and pass the returned context ID to the actions inside it.
* **Late listeners:** A popup written with `document.write`, or a same-origin popup that reuses its first blank page, gets its listeners about 0.1–0.3 s after the page's content loads, logged as `[USER-ACTION-SCOPE] status=ensured`. An action within that gap may be missed, so wait for the popup to settle before operating it. Like the reattachment above, this runs only inside `RecordEventsForSeconds`.
* **Late scope:** An action that arrives before the wrapper knows which window it came from is held briefly and then logged with `scopeDeferred=true`. Its time stamp is the original one, so it can appear after later lines; order by time.
* **Counts:** `[USER-ACTION-SCOPE-STATS]` at the end of the log counts the windows added (`scopeContexts`, `openedContexts`) and the actions discarded from unrelated tabs (`outOfScopeDropped`). Their content is not logged.
* **`noopener` popups:** On Edge, a page opened with `rel="noopener"` had no `[RES]` line for its document in every test, and stays open at the end of the log. The log's `LEGEND` lists this as a known observation; it does not mean a wait was too short.

##### Recording downloads

`StartDiscoveryLog` subscribes to the browser's download events, so a download is written to the timeline whether you started it by hand or `ExecuteDownloads` started it:

```text
[DOWNLOAD-WILL-BEGIN] ctx=... | download=(missing) | navigation=00d51a00-... | filename=630272.xlsx | url=<normalized key>
[DOWNLOAD-END] ctx=... | download=(missing) | navigation=00d51a00-... | status=complete | filepath=630272 (1).xlsx
```

* **Pairing:** The two lines of one download share the `navigation` ID. Edge left `download` empty (`(missing)`) in every test; the pair is then matched by `ctx` + `navigation`.
* **Privacy:** In the saved log, `url` goes through the same normalization as network keys, which removes most query values, and `filepath` is only the file name. Normalization keeps `rpcids` and identifier-shaped `action` values and does not touch the path, so review the log before sharing it. The Immediate Window (with `DebugMode`) still shows both in full.
* **Status:** `complete` and `canceled` are the browser's report; the file on disk is not checked. A `[RES] 200` followed by `[ERR] net::ERR_ABORTED` for the same file is often just the handoff to the download manager and does not by itself mean success or failure.
* **Availability:** The `CONFIG` line shows `downloadEvents=on`. If the browser refuses the subscription it shows `unavailable` and the recording continues without download lines; a log without download lines then says nothing about whether a download happened.
* **Replay:** Use `ExecuteDownloads` for each click followed by `[DOWNLOAD-WILL-BEGIN]`.

#### OpenDiscoveryStopTab

Opens a separate tab titled *BiDi Recorder - Stop* with a **STOP RECORDING** button, then brings the recorded tab back to the front. Returns the new tab's browsing-context ID. Call it after `StartDiscoveryLog` and the first navigation, and before `RecordEventsForSeconds`.

While `RecordEventsForSeconds` runs, it returns early when:

* **STOP RECORDING is clicked:** logged as `[DISCOVERY-STOP] source=control-tab`.
* **The STOP tab is closed:** logged as `[DISCOVERY-STOP] source=control-tab-closed`.

If neither happens, it runs for the given seconds and logs `[DISCOVERY-STOP] source=time-limit`. `[DISCOVERY-CONTROL] status=ready` marks when the tab was opened.

Nothing is added to the recorded page. The button lives in the separate tab, and the stop message is accepted only from that tab and only with the token of the current recording, so the recorded page cannot end the recording. The STOP click is not written as a `[USER-ACTION]`. It works with or without `captureUserActions`.

Only one STOP tab can be open at a time. `StartDiscoveryLog` raises an error while a STOP tab from the previous recording is still registered; call `CloseDiscoveryStopTab` first.

#### CloseDiscoveryStopTab

Closes the STOP tab opened by `OpenDiscoveryStopTab`. If the user already closed it, nothing is sent. It does not stop the recording; call it before `StopAndSaveDiscoveryLog`. Calling it when no STOP tab is open does nothing.

#### DiscoveryStopRequested

`True` when the last recording was ended from the STOP tab, by the button or by closing the tab. `False` when it ran to its time limit.

```VBA
bidi.RecordEventsForSeconds 300
If bidi.DiscoveryStopRequested Then Debug.Print "Stopped by the user"
```

#### StopAndSaveDiscoveryLog([filePath])

Stops Discovery Log recording and saves the captured timeline to the specified file. Before recording is disabled, the method drains queued events so that events already received by the communicator are not omitted from the saved log.

* **filePath** (String): Optional output path (Default: `.\discovery_log.txt`). Relative paths are resolved against the document/project location. If the file already exists, it is overwritten.

The log is saved as UTF-8 without a byte-order mark (BOM) and includes the analysis request, configuration details, signal diagnostics, suppressed-noise summary, and the recorded timeline.

Near the end of the log, the `[RECORDER-QUEUE-STATS]` line shows whether the Recorder kept up with the browser. If `asyncLossSinceStart` is not 0, some events were lost; the part lost because a single message exceeded the 5 MiB receive limit is shown in parentheses, for example `asyncLossSinceStart=2 (transportOversize=2, critical=0)`. Such messages are usually image requests whose URL is a huge `data:` URI, and this loss is expected. Since v8.0 other causes are listed when nonzero, such as `parsedOversize=` for an event over the 512 KiB parse limit. `critical=0` means no context, download, or file-dialog event was lost, so the loss did not affect waits or captures.

With `captureUserActions`, the method first removes the recorder's listeners from every frame. Each frame gets at most 2 seconds to answer. A frame that does not answer, typically an embedded social-media button, is named in a `[USER-ACTION-CLEANUP-WARN] ctx=...` line and the save continues; the listeners left there do nothing after the recording ends.

```VBA
' Stop recording and save the AI-ready log
bidi.StopAndSaveDiscoveryLog "C:\temp\discovery_log.txt"
```

The saved file can then be provided to an AI to support diagnosis and wait-condition design. In other words, the Discovery Log is not merely an execution log. It is a diagnostic tool for discovering what should be waited for when automating unknown third-party SPA sites.

# 4 Operation from a launched browser

Based on experiments with the following code, I confirmed that WebDriver BiDi can be enabled and events can be detected even from an already launched instance of Edge.

```VBA
'=================================================
' Automatically operate a browser in a logged-in state via remote debugging.
' Start from an already launched state via a shortcut.
'=================================================
' Set the shortcut target as follows:
' "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe" --remote-debugging-port=9222 --user-data-dir="C:\EdgeDebugProfile"
'=================================================

Dim caps As SeleniumVBA.WebCapabilities
  
Set driver = SeleniumVBA.New_WebDriver
driver.StartEdge
    
Set caps = driver.CreateCapabilities(initializeFromSettingsFile:=False)
caps.SetDebuggerAddress "localhost:9222"
  
' Enable BiDi (Required to be True for this program)
caps.EnableBiDiMode
    
driver.OpenBrowser caps

' (Continued...)
```

> **Note:** Pages that were already open before `ConnectTo` are not covered by the Global Shadow DOM Unlocker. Reload such a page before using `searchShadow:=True` on closed ShadowRoots.

# 5 The JavaScript-First Strategy

In the `BiDiCommandWrapper` class, we adopt a strategy of "delegating to JavaScript" via `script.callFunction` rather than firing repetitive, native BiDi commands.

This approach compensates for VBA's single-threaded nature and minimizes communication overhead. Below are the three primary advantages of offloading processing to JavaScript.

### 1. Drastic Reduction in Round-trips (Preventing VBA Freezes)

The greatest challenge in VBA automation is the "Excel is not responding" state caused by synchronous communication latency.

A typical sequence—Find Element → Get Coordinates → Scroll → Click—requires at least four round-trips if executed using individual BiDi commands.

By wrapping this logic into a single JavaScript snippet and sending it via `script.callFunction`, the entire process is completed internally by the browser. VBA only needs to send one command and wait for a single response, significantly reducing round-trips and the risk of UI stalls.

The Shadow DOM search follows the same strategy: the recursive walk through every ShadowRoot and the XPath evaluation in each root are completed inside one `script.callFunction`, however deeply the target is nested.

Command-correlation waits intentionally do **not** pump Office messages by default (`AllowUiPump=False`). This avoids unexpected VBA re-entry. For unusually long synchronous commands, callers can explicitly set `bidi.AllowUiPump = True` when UI responsiveness is required and re-entry is acceptable.

### 2. Minimizing Data "Translation" Costs

The raw data returned by WebDriver BiDi often consists of deeply nested and complex JSON structures. Parsing these in VBA is CPU-intensive and leads to overly complicated code.

To avoid this, we let the JavaScript side process the data and return a simplified string, such as:

```JavaScript
JSON.stringify({status: 'ok', value: isVisible})
```

Every script result passes through one stringification point (the Safety Shell), so the VBA side always receives a payload of the same predictable shape and only needs to unwrap it. This keeps the overall processing remarkably lightweight.

### 3. Implementing Advanced Logic Beyond BiDi Standards

The current WebDriver BiDi specification is still evolving and lacks high-level features that are essential for stable automation, such as "Is the element visible to the user?" (Visibility) or "Has network activity ceased?" (Network Idle).

Advanced monitoring—such as using `MutationObserver` to track DOM changes or hooking into `fetch`/XHR to monitor traffic—can only be performed by JavaScript within the browser context.

We utilize BiDi primarily as a "high-speed tunnel" to inject JavaScript, allowing the browser's native capabilities to handle the complex logic.

### Summary

By offloading suitable logic to JavaScript, SeleniumVBA reduces communication bottlenecks and complex VBA-side parsing while retaining explicit control over synchronization, timeouts, and Office UI pumping. This provides a robust browser-control model for the VBA environment without relying on fixed delays.