# VB6-WebBrowser-WebView2

Drop-in VB6 `UserControl` modeled on Microsoft's classic `ieframe.dll` `WebBrowser` control, backed by Edge WebView2 via wqweto's `cWebView2`. No OCX build or COM registration needed - add the source files straight to a VB6 Std-EXE project.

![VB6 WebBrowser Control Demo](screenshot.png)

## Features

- Classic `ieframe.dll` surface (`Navigate`, `Navigate2`, `GoBack`, `GoForward`, `GoHome`, `Refresh`, `Refresh2`, `Stop_`, `ExecWB`, `LocationURL`, `LocationName`, `Busy`, `ReadyState`, `Silent`, and navigation events)
- Automatic or manual WebView2 initialization (`AutoInit`, `Initialize`, `Shutdown`, `LastError`) with queued navigation if `Navigate` is called during startup
- Script execution and DOM helpers (`ExecuteScript`, `jsRun`, `jsRunAsync`, `jsProp`, `jsCallByName`, `DocumentHTML`, `DocumentText`, `GetElementValue`, `SetElementValue`, `ClickElement`, `InjectCSS`, `FindText`)
- Host-object and message bridge (`AddObject`, `RemoveObject`, `PostWebMessageAsString`, `PostWebMessageAsJson`, `JSMessage`, `JSAsyncResult`)
- Page capture and printing (`CapturePreview`, `SaveScreenshot`, `PrintToPdf`, `PrintToPdfStream`, `ShowPrintUI`)
- Cookies, browsing data, virtual host folder mapping, dark mode (`PreferredColorScheme`), and DevTools protocol access

## Requirements

- Visual Basic 6.0 (SP6 recommended)
- Windows with Microsoft Edge WebView2 Evergreen Runtime installed (preinstalled on Windows 11)

## Drop-In Files

All files needed for a Std-EXE project sit in one folder:

| File | Purpose |
|---|---|
| `WebBrowser.ctl` | Drop-in `UserControl` (`ieframe.dll` API + WebView2 helpers) |
| `WebBrowser.ctx` | Control toolbox bitmap |
| `cWebView2.cls` | Plain VB6 WebView2 wrapper by wqweto |
| `cWebView2Callback.cls` | Callback sink helper class for `cWebView2` |
| `VBWebView2Impl.tlb` | Compile-time companion typelib (not needed at runtime) |
| `WebView2Loader.dll` | Microsoft Edge WebView2 loader DLL (ship next to your EXE or in `\External`) |

> Note: `cWebView2.cls` includes a small change in `NavigateWithWebResourceRequest` (`ContentStream As IUnknown`) so `WebBrowser.Navigate` can pass raw `PostData` streams.

## Setup in VB6

1. Open your VB6 Standard EXE project.
2. Go to **Project -> References...**, click **Browse...**, and select `VBWebView2Impl.tlb`.
3. Go to **Project -> Add File...** and add:
   - `cWebView2Callback.cls`
   - `cWebView2.cls`
   - `WebBrowser.ctl`
4. Place `WebBrowser` from the Toolbox onto a Form.
5. Put `WebView2Loader.dll` next to your compiled `.exe` (or in an `External\` subfolder, or any parent folder).

## Quick Start

```vb
Private Sub Form_Load()
    wb.HomeURL = "https://example.com"
    wb.Navigate "https://example.com"
End Sub

Private Sub wb_DocumentComplete(ByVal pDisp As Object, URL As Variant)
    Caption = wb.LocationName & " - " & CStr(URL)
    Debug.Print wb.jsRun("eval", "1 + 2")
    wb.SaveScreenshot App.Path & "\page.png", wbImagePNG
End Sub
```

## API Overview

### Classic `ieframe.dll` Compatibility
- **Properties:** `LocationURL`, `LocationName`, `Busy`, `ReadyState`, `StatusText`, `Silent`, `CanGoBack`, `CanGoForward`, `hWnd`
- **Methods:** `Navigate`, `Navigate2`, `GoBack`, `GoForward`, `GoHome`, `Refresh`, `Refresh2`, `Stop_` (`Stop` is a VB6 keyword), `ExecWB` (`OLECMDID_PRINT`, `OLECMDID_PRINTPREVIEW`, `OLECMDID_CUT`, `OLECMDID_COPY`, `OLECMDID_PASTE`, `OLECMDID_SELECTALL`, `OLECMDID_REFRESH`, `OLECMDID_STOP`, `OLECMDID_FIND`, `OLECMDID_OPTICAL_ZOOM`)
- **Events:** `BeforeNavigate2`, `NavigateComplete2`, `DocumentComplete`, `NavigateError`, `TitleChange`, `StatusTextChange`, `CommandStateChange`, `WindowClosing`

### WebView2 & Helpers
- **Lifecycle & Config:** `AutoInit` (default `True`), `Initialize`, `Shutdown`, `IsInitialized`, `LastError`, `UserDataFolder`, `AdditionalBrowserArguments`, `InitTimeoutSeconds`, `WebView`
- **Navigation & DOM:** `NavigateSync`, `NavigateToString`, `DocumentHTML`, `DocumentText`, `GetElementValue`, `SetElementValue`, `ClickElement`, `InjectCSS`, `ScrollTo`, `ScrollToBottom`, `FindText`
- **JS Interop:** `ExecuteScript`, `AddScriptToExecuteOnDocumentCreated`, `jsRun`, `jsRunAsync`, `jsProp`, `jsCallByName`, `jsLastError`, `jsCallTimeOutSeconds`, `AddObject`, `RemoveObject`, `PostWebMessageAsString`, `PostWebMessageAsJson`, `CallDevToolsProtocolMethod`, `CallDevToolsProtocolMethodForSession`
- **Capture, Print & Data:** `CapturePreview`, `SaveScreenshot`, `PrintToPdf`, `PrintToPdfStream`, `ShowPrintUI`, `GetCookies`, `AddOrUpdateCookie`, `DeleteCookies`, `DeleteAllCookies`, `ClearBrowsingData`, `ClearBrowsingDataAll`
- **Hosting, Power & Diagnostics:** `SetVirtualHostNameToFolderMapping`, `ClearVirtualHostNameToFolderMapping`, `AddWebResourceRequestedFilter`, `RemoveWebResourceRequestedFilter`, `TrySuspend`, `ResumeFromSuspend`, `IsSuspended`, `OpenDevToolsWindow`, `OpenTaskManagerWindow`, `OpenDefaultDownloadDialog`, `CloseDefaultDownloadDialog`
- **Settings:** `ZoomFactor`, `UserAgent`, `PreferredColorScheme`, `ContextMenuEnabled`, `DevToolsEnabled`, `ScriptEnabled`, `StatusBarEnabled`, `IsMuted`, `IsDocumentPlayingAudio`, `ContainsFullScreenElement`, `BrowserVersion`, `BrowserProcessId`, `ProfileName`, `ProfilePath`, `DefaultDownloadFolderPath`, `IsZoomControlEnabled`, `IsPinchZoomEnabled`, `IsSwipeNavigationEnabled`, `IsBuiltInErrorPageEnabled`, `AreBrowserAcceleratorKeysEnabled`, `IsPasswordAutosaveEnabled`, `IsGeneralAutofillEnabled`, `AreHostObjectsAllowed`, `IsWebMessageEnabled`
- **Events:** `InitComplete`, `DOMContentLoaded`, `NewWindowRequested`, `JSMessage`, `JSAsyncResult`, `ScriptDialogOpening`, `PermissionRequested`, `DownloadStarting`, `ContextMenuRequested`, `BasicAuthenticationRequested`, `WebResourceRequested`, `WebResourceResponseReceived`, `ZoomFactorChanged`, `ContainsFullScreenElementChanged`, `ProcessFailed`

## Test Project

Open [test/TestBrowser.vbp](test/TestBrowser.vbp) in the VB6 IDE to try navigation, dark mode, JS calls, CSS injection, screenshots, and PDF export.

## Credits & License

- Built on `cWebView2` by Vladimir Vissoultchev (wqweto) (MIT License)
- Released under the [MIT License](LICENSE)
