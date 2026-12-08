VERSION 5.00
Begin VB.UserControl WebBrowser 
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
   ToolboxBitmap   =   "WebBrowser.ctx":0000
End
Attribute VB_Name = "WebBrowser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
' USERCONTROL: WebBrowser
' Drop-in VB6 UserControl modeled on Microsoft's classic ieframe.dll
' WebBrowser control, backed by wqweto's pure-VB6 cWebView2 wrapper.
'
' Required files in the same project folder:
'   - WebBrowser.ctl / WebBrowser.ctx
'   - cWebView2.cls
'   - cWebView2Callback.cls
'   - VBWebView2Impl.tlb (Project Reference)
'   - WebView2Loader.dll (shipped next to compiled EXE or in \External)
'=========================================================================
Option Explicit

'=========================================================================
' Public Enums (ieframe.dll compatibility + WebView2 helpers)
'=========================================================================

Public Enum WebBrowserReadyState
    READYSTATE_UNINITIALIZED = 0
    READYSTATE_LOADING = 1
    READYSTATE_LOADED = 2
    READYSTATE_INTERACTIVE = 3
    READYSTATE_COMPLETE = 4
End Enum

Public Enum CommandStateChangeConstants
    CSC_UPDATECOMMANDS = -1
    CSC_NAVIGATEFORWARD = 1
    CSC_NAVIGATEBACK = 2
End Enum

Public Enum RefreshConstants
    REFRESH_NORMAL = 0
    REFRESH_IFEXPIRED = 1
    REFRESH_COMPLETELY = 3
End Enum

Public Enum OLECMDID
    OLECMDID_OPEN = 1
    OLECMDID_NEW = 2
    OLECMDID_SAVE = 3
    OLECMDID_SAVEAS = 4
    OLECMDID_PRINT = 6
    OLECMDID_PRINTPREVIEW = 7
    OLECMDID_CUT = 11
    OLECMDID_COPY = 12
    OLECMDID_PASTE = 13
    OLECMDID_SELECTALL = 17
    OLECMDID_REFRESH = 22
    OLECMDID_STOP = 23
    OLECMDID_FIND = 32
    OLECMDID_OPTICAL_ZOOM = 63
End Enum

Public Enum OLECMDEXECOPT
    OLECMDEXECOPT_DODEFAULT = 0
    OLECMDEXECOPT_PROMPTUSER = 1
    OLECMDEXECOPT_DONTPROMPTUSER = 2
    OLECMDEXECOPT_SHOWHELP = 3
End Enum

Public Enum WebBrowserColorScheme
    wbColorSchemeAuto = 0
    wbColorSchemeLight = 1
    wbColorSchemeDark = 2
End Enum

Public Enum WebBrowserImageFormat
    wbImagePNG = 0
    wbImageJPEG = 1
End Enum

Public Enum WebBrowserPrintDialogKind
    wbPrintDialogBrowser = 0
    wbPrintDialogSystem = 1
End Enum

Public Enum WebBrowserHostResourceAccess
    wbHostAccessDeny = 0
    wbHostAccessAllow = 1
    wbHostAccessDenyCors = 2
End Enum

Public Enum WebBrowserBrowsingDataKinds
    wbBrowsingDataFileSystems = &H1
    wbBrowsingDataIndexedDB = &H2
    wbBrowsingDataLocalStorage = &H4
    wbBrowsingDataWebSQL = &H8
    wbBrowsingDataCacheStorage = &H10
    wbBrowsingDataAllDomStorage = &H20
    wbBrowsingDataCookies = &H40
    wbBrowsingDataAllSite = &H80
    wbBrowsingDataDiskCache = &H100
    wbBrowsingDataDownloadHistory = &H200
    wbBrowsingDataGeneralAutofill = &H400
    wbBrowsingDataPasswordAutosave = &H800
    wbBrowsingDataBrowsingHistory = &H1000
    wbBrowsingDataSettings = &H2000
    wbBrowsingDataAllProfile = &H3FFF
End Enum

Public Enum WebBrowserCookieSameSite
    wbSameSiteNone = 0
    wbSameSiteLax = 1
    wbSameSiteStrict = 2
End Enum

'=========================================================================
' Public Events
'=========================================================================

' Classic ieframe.dll events
Public Event BeforeNavigate2(ByVal pDisp As Object, URL As Variant, Flags As Variant, TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)
Public Event NavigateComplete2(ByVal pDisp As Object, URL As Variant)
Public Event DocumentComplete(ByVal pDisp As Object, URL As Variant)
Public Event NavigateError(ByVal pDisp As Object, URL As Variant, Frame As Variant, StatusCode As Variant, Cancel As Boolean)
Public Event TitleChange(ByVal Text As String)
Public Event StatusTextChange(ByVal Text As String)
Public Event CommandStateChange(ByVal Command As Long, ByVal Enable As Boolean)
Public Event WindowClosing(ByVal IsChildWindow As Boolean, Cancel As Boolean)

' Modern WebView2 events
Public Event InitComplete()
Public Event DOMContentLoaded()
Public Event NewWindowRequested(ByVal URI As String, ByVal IsUserInitiated As Boolean, Handled As Boolean)
Public Event JSMessage(ByVal MessageName As String, ByVal MessageContent As String, JSONContent As Collection)
Public Event JSAsyncResult(Result As Variant, ByVal Token As Currency, ByVal ErrString As String)
Public Event ScriptDialogOpening(ByVal DialogKind As Long, Accept As Boolean, ResultText As String, ByVal URI As String, ByVal Message As String, ByVal DefaultText As String)
Public Event PermissionRequested(ByVal IsUserInitiated As Boolean, State As Long, ByVal URI As String, ByVal PermissionKind As Long)
Public Event DownloadStarting(ByVal URI As String, ByVal MimeType As String, ByVal LocalSuggestedPath As String, ByVal LocalSuggestedFile As String, CancelBrowserDialog As Boolean, CancelDownloadOp As Boolean, NewLocalFilePath As String)
Public Event ContextMenuRequested(ByVal PageURI As String, ByVal LinkURI As String, ByVal SelectionText As String, ByVal ScreenX As Long, ByVal ScreenY As Long, Handled As Boolean)
Public Event BasicAuthenticationRequested(ByVal URI As String, ByVal Challenge As String, UserName As String, Password As String, Cancel As Boolean)
Public Event WebResourceRequested(ByVal URI As String, ByVal FilterType As Long, Permit As Long)
Public Event WebResourceResponseReceived(ByVal ReqURI As String, ByVal ReqMethod As String, ByVal RespStatus As Long, ByVal RespReasonPhrase As String, RespHeaders As Collection)
Public Event ZoomFactorChanged()
Public Event ContainsFullScreenElementChanged()
Public Event ProcessFailed()

'=========================================================================
' Win32 API
'=========================================================================

Private Declare Function SHCreateMemStream Lib "shlwapi" (pInit As Any, ByVal cbInit As Long) As IUnknown

'=========================================================================
' Private State
'=========================================================================

Private WithEvents m_oWebView       As cWebView2
Attribute m_oWebView.VB_VarHelpID = -1

Private m_bInitialized              As Boolean
Private m_bInitializing             As Boolean
Private m_bTerminated               As Boolean
Private m_bBusy                     As Boolean
Private m_eReadyState               As WebBrowserReadyState
Private m_sCurrentURL               As String
Private m_sLastError                As String
Private m_bLastCanGoBack            As Boolean
Private m_bLastCanGoForward         As Boolean
Private m_bHasPendingNav            As Boolean
Private m_sPendingURL               As String
Private m_vPendingPostData          As Variant
Private m_vPendingHeaders           As Variant

' Persisted configuration / queued pre-init settings
Private m_bAutoInit                 As Boolean
Private m_sHomeURL                  As String
Private m_sUserDataFolder           As String
Private m_sAdditionalBrowserArgs    As String
Private m_dblInitTimeoutSeconds     As Double
Private m_bSilent                   As Boolean
Private m_bContextMenuEnabled       As Boolean
Private m_bDevToolsEnabled          As Boolean
Private m_bScriptEnabled            As Boolean
Private m_bStatusBarEnabled         As Boolean
Private m_dblZoomFactor             As Double
Private m_eColorScheme              As WebBrowserColorScheme
Private m_sUserAgent                As String
Private m_bIsMuted                  As Boolean
Private m_bIsZoomControlEnabled     As Boolean
Private m_bIsPinchZoomEnabled       As Boolean
Private m_bIsSwipeNavEnabled        As Boolean
Private m_bIsBuiltInErrorEnabled    As Boolean
Private m_bAreAccelKeysEnabled      As Boolean
Private m_bIsPasswordAutosave       As Boolean
Private m_bIsGeneralAutofill        As Boolean
Private m_bAreHostObjectsAllowed    As Boolean
Private m_bIsWebMessageEnabled      As Boolean
Private m_dblJsTimeoutSeconds       As Double
Private m_sDefaultDownloadFolder    As String

'=========================================================================
' UserControl Lifecycle
'=========================================================================

Private Sub UserControl_InitProperties()
    pvSetDefaultProps
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    pvSetDefaultProps
    m_bAutoInit = PropBag.ReadProperty("AutoInit", True)
    m_sHomeURL = PropBag.ReadProperty("HomeURL", "about:blank")
    m_sUserDataFolder = PropBag.ReadProperty("UserDataFolder", vbNullString)
    m_sAdditionalBrowserArgs = PropBag.ReadProperty("AdditionalBrowserArguments", vbNullString)
    m_dblInitTimeoutSeconds = PropBag.ReadProperty("InitTimeoutSeconds", 10#)
    If m_dblInitTimeoutSeconds <= 0 Then m_dblInitTimeoutSeconds = 10#
    m_bSilent = PropBag.ReadProperty("Silent", False)
    m_bContextMenuEnabled = PropBag.ReadProperty("ContextMenuEnabled", True)
    m_bDevToolsEnabled = PropBag.ReadProperty("DevToolsEnabled", True)
    m_bScriptEnabled = PropBag.ReadProperty("ScriptEnabled", True)
    m_bStatusBarEnabled = PropBag.ReadProperty("StatusBarEnabled", True)
    m_dblZoomFactor = PropBag.ReadProperty("ZoomFactor", 1#)
    If m_dblZoomFactor <= 0 Then m_dblZoomFactor = 1#
    m_eColorScheme = PropBag.ReadProperty("PreferredColorScheme", wbColorSchemeAuto)
    If m_eColorScheme < wbColorSchemeAuto Or m_eColorScheme > wbColorSchemeDark Then
        m_eColorScheme = wbColorSchemeAuto
    End If
    m_sUserAgent = PropBag.ReadProperty("UserAgent", vbNullString)
    m_bIsMuted = PropBag.ReadProperty("IsMuted", False)
    m_bIsZoomControlEnabled = PropBag.ReadProperty("IsZoomControlEnabled", True)
    m_bIsPinchZoomEnabled = PropBag.ReadProperty("IsPinchZoomEnabled", True)
    m_bIsSwipeNavEnabled = PropBag.ReadProperty("IsSwipeNavigationEnabled", True)
    m_bIsBuiltInErrorEnabled = PropBag.ReadProperty("IsBuiltInErrorPageEnabled", True)
    m_bAreAccelKeysEnabled = PropBag.ReadProperty("AreBrowserAcceleratorKeysEnabled", True)
    m_bIsPasswordAutosave = PropBag.ReadProperty("IsPasswordAutosaveEnabled", False)
    m_bIsGeneralAutofill = PropBag.ReadProperty("IsGeneralAutofillEnabled", True)
    m_bAreHostObjectsAllowed = PropBag.ReadProperty("AreHostObjectsAllowed", True)
    m_bIsWebMessageEnabled = PropBag.ReadProperty("IsWebMessageEnabled", True)
    m_dblJsTimeoutSeconds = PropBag.ReadProperty("jsCallTimeOutSeconds", 8#)
    If m_dblJsTimeoutSeconds < 0 Then m_dblJsTimeoutSeconds = 0#
    m_sDefaultDownloadFolder = PropBag.ReadProperty("DefaultDownloadFolderPath", vbNullString)
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    Call PropBag.WriteProperty("AutoInit", m_bAutoInit, True)
    Call PropBag.WriteProperty("HomeURL", m_sHomeURL, "about:blank")
    Call PropBag.WriteProperty("UserDataFolder", m_sUserDataFolder, vbNullString)
    Call PropBag.WriteProperty("AdditionalBrowserArguments", m_sAdditionalBrowserArgs, vbNullString)
    Call PropBag.WriteProperty("InitTimeoutSeconds", m_dblInitTimeoutSeconds, 10#)
    Call PropBag.WriteProperty("Silent", m_bSilent, False)
    Call PropBag.WriteProperty("ContextMenuEnabled", m_bContextMenuEnabled, True)
    Call PropBag.WriteProperty("DevToolsEnabled", m_bDevToolsEnabled, True)
    Call PropBag.WriteProperty("ScriptEnabled", m_bScriptEnabled, True)
    Call PropBag.WriteProperty("StatusBarEnabled", m_bStatusBarEnabled, True)
    Call PropBag.WriteProperty("ZoomFactor", m_dblZoomFactor, 1#)
    Call PropBag.WriteProperty("PreferredColorScheme", m_eColorScheme, wbColorSchemeAuto)
    Call PropBag.WriteProperty("UserAgent", m_sUserAgent, vbNullString)
    Call PropBag.WriteProperty("IsMuted", m_bIsMuted, False)
    Call PropBag.WriteProperty("IsZoomControlEnabled", m_bIsZoomControlEnabled, True)
    Call PropBag.WriteProperty("IsPinchZoomEnabled", m_bIsPinchZoomEnabled, True)
    Call PropBag.WriteProperty("IsSwipeNavigationEnabled", m_bIsSwipeNavEnabled, True)
    Call PropBag.WriteProperty("IsBuiltInErrorPageEnabled", m_bIsBuiltInErrorEnabled, True)
    Call PropBag.WriteProperty("AreBrowserAcceleratorKeysEnabled", m_bAreAccelKeysEnabled, True)
    Call PropBag.WriteProperty("IsPasswordAutosaveEnabled", m_bIsPasswordAutosave, False)
    Call PropBag.WriteProperty("IsGeneralAutofillEnabled", m_bIsGeneralAutofill, True)
    Call PropBag.WriteProperty("AreHostObjectsAllowed", m_bAreHostObjectsAllowed, True)
    Call PropBag.WriteProperty("IsWebMessageEnabled", m_bIsWebMessageEnabled, True)
    Call PropBag.WriteProperty("jsCallTimeOutSeconds", m_dblJsTimeoutSeconds, 8#)
    Call PropBag.WriteProperty("DefaultDownloadFolderPath", m_sDefaultDownloadFolder, vbNullString)
End Sub

Private Sub UserControl_Paint()
    Dim sLabel  As String
    Dim sngX    As Single
    Dim sngY    As Single

    If pvIsUserMode() Then
        Exit Sub
    End If
    On Error Resume Next
    If UserControl.ScaleWidth > 0 And UserControl.ScaleHeight > 0 Then
        UserControl.Line (0, 0)-(UserControl.ScaleWidth, UserControl.ScaleHeight), &H00F5F5F5, BF
    End If
    If UserControl.ScaleWidth > Screen.TwipsPerPixelX And UserControl.ScaleHeight > Screen.TwipsPerPixelY Then
        UserControl.Line (0, 0)-(UserControl.ScaleWidth - Screen.TwipsPerPixelX, UserControl.ScaleHeight - Screen.TwipsPerPixelY), &H00A0A0A0, B
    End If
    sLabel = "WebBrowser (WebView2)"
    UserControl.ForeColor = &H00404040
    sngX = (UserControl.ScaleWidth - UserControl.TextWidth(sLabel)) / 2
    sngY = (UserControl.ScaleHeight - UserControl.TextHeight(sLabel)) / 2
    If sngX < 60 Then sngX = 60
    If sngY < 60 Then sngY = 60
    UserControl.CurrentX = sngX
    UserControl.CurrentY = sngY
    UserControl.Print sLabel
End Sub

Private Sub UserControl_Show()
    If Not pvIsUserMode() Then
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.SyncSizeToHostWindow
    ElseIf m_bAutoInit Then
        Call Initialize
    End If
End Sub

Private Sub UserControl_Resize()
    If Not pvIsUserMode() Then
        UserControl.Refresh
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.SyncSizeToHostWindow
    End If
End Sub

Private Sub UserControl_EnterFocus()
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.SetFocus
    End If
End Sub

Private Sub UserControl_Terminate()
    m_bTerminated = True
    Shutdown
End Sub

'=========================================================================
' Initialization & Shutdown
'=========================================================================

Public Function Initialize( _
        Optional ByVal UserDataFolder As String, _
        Optional ByVal AdditionalBrowserArguments As String, _
        Optional ByVal BrowserInstallPath As String) As Boolean
    Dim sUserData   As String
    Dim sExtraArgs  As String
    Dim lBindRes    As Long

    If m_bTerminated Or Not pvIsUserMode() Then
        Exit Function
    End If
    If m_bInitialized Then
        Initialize = True
        Exit Function
    End If
    If m_bInitializing Then
        Exit Function
    End If
    m_bInitializing = True
    m_sLastError = vbNullString

    On Error GoTo EH
    sUserData = IIf(LenB(UserDataFolder) <> 0, UserDataFolder, m_sUserDataFolder)
    sExtraArgs = IIf(LenB(AdditionalBrowserArguments) <> 0, AdditionalBrowserArguments, m_sAdditionalBrowserArgs)
    If LenB(UserDataFolder) <> 0 Then m_sUserDataFolder = UserDataFolder
    If LenB(AdditionalBrowserArguments) <> 0 Then m_sAdditionalBrowserArgs = AdditionalBrowserArguments

    Set m_oWebView = New cWebView2
    lBindRes = m_oWebView.BindTo(UserControl.hWnd, m_dblInitTimeoutSeconds, BrowserInstallPath, sUserData, sExtraArgs)
    If m_bTerminated Or m_oWebView Is Nothing Then
        Shutdown
        Exit Function
    End If
    If lBindRes <> 1 Then
        m_sLastError = "WebView2 BindTo failed (Ensure WebView2 Runtime and WebView2Loader.dll are available)."
        Set m_oWebView = Nothing
        m_bInitializing = False
        Exit Function
    End If

    m_bInitialized = True
    m_bInitializing = False
    pvApplyAllSettings
    On Error Resume Next
    m_oWebView.SyncSizeToHostWindow
    On Error GoTo 0
    Initialize = True
    RaiseEvent InitComplete
    If m_bHasPendingNav And m_bInitialized And Not m_bTerminated Then
        Dim sPendingURL     As String
        Dim vPendingPost    As Variant
        Dim vPendingHdrs    As Variant
        sPendingURL = m_sPendingURL
        pvAssignVariant vPendingPost, m_vPendingPostData
        pvAssignVariant vPendingHdrs, m_vPendingHeaders
        m_bHasPendingNav = False
        m_sPendingURL = vbNullString
        m_vPendingPostData = Empty
        m_vPendingHeaders = Empty
        Call Navigate(sPendingURL, , , vPendingPost, vPendingHdrs)
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
    m_bInitializing = False
    On Error Resume Next
    If Not m_oWebView Is Nothing Then
        m_oWebView.Shutdown
        Set m_oWebView = Nothing
    End If
End Function

Public Sub Shutdown()
    On Error Resume Next
    If Not m_oWebView Is Nothing Then
        m_oWebView.Shutdown
        Set m_oWebView = Nothing
    End If
    m_bInitialized = False
    m_bInitializing = False
    m_bBusy = False
    m_eReadyState = READYSTATE_UNINITIALIZED
    m_bLastCanGoBack = False
    m_bLastCanGoForward = False
    m_sCurrentURL = vbNullString
    m_bHasPendingNav = False
    m_sPendingURL = vbNullString
    m_vPendingPostData = Empty
    m_vPendingHeaders = Empty
End Sub

Public Property Get IsInitialized() As Boolean
    IsInitialized = m_bInitialized
End Property

Public Property Get LastError() As String
    LastError = m_sLastError
End Property

Public Property Get WebView() As Object
    Set WebView = m_oWebView
End Property

'=========================================================================
' Classic ieframe.dll Properties
'=========================================================================

Public Property Get LocationURL() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        LocationURL = m_oWebView.DocumentURL
        If LenB(LocationURL) = 0 Then
            LocationURL = m_sCurrentURL
        End If
    Else
        LocationURL = m_sCurrentURL
    End If
End Property

Public Property Get LocationName() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        LocationName = m_oWebView.DocumentTitle
    End If
End Property

Public Property Get Busy() As Boolean
    Busy = m_bBusy
End Property

Public Property Get ReadyState() As WebBrowserReadyState
    ReadyState = m_eReadyState
End Property

Public Property Get StatusText() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        StatusText = m_oWebView.StatusBarText
    End If
End Property

Public Property Get CanGoBack() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        CanGoBack = m_oWebView.CanGoBack
    End If
End Property

Public Property Get CanGoForward() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        CanGoForward = m_oWebView.CanGoForward
    End If
End Property

Public Property Get hWnd() As Long
    On Error Resume Next
    hWnd = UserControl.hWnd
End Property

Public Property Get Silent() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        Silent = Not m_oWebView.AreDefaultScriptDialogsEnabled
    Else
        Silent = m_bSilent
    End If
End Property

Public Property Let Silent(ByVal bValue As Boolean)
    m_bSilent = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.AreDefaultScriptDialogsEnabled = Not bValue
        On Error GoTo 0
    End If
    PropertyChanged "Silent"
End Property

'=========================================================================
' Classic ieframe.dll Navigation & Command Methods
'=========================================================================

Public Sub Navigate( _
        ByVal URL As String, _
        Optional Flags As Variant, _
        Optional TargetFrameName As Variant, _
        Optional PostData As Variant, _
        Optional Headers As Variant)
    Dim sHeaders    As String
    Dim sMethod     As String
    Dim oStream     As IUnknown
    Dim bHasPost    As Boolean
    Dim bHasHeaders As Boolean

    On Error GoTo EH
    m_sLastError = vbNullString
    If LenB(URL) = 0 Then
        Exit Sub
    End If
    If Not m_bInitialized And m_bInitializing Then
        m_bHasPendingNav = True
        m_sPendingURL = URL
        If Not IsMissing(PostData) Then
            pvAssignVariant m_vPendingPostData, PostData
        Else
            m_vPendingPostData = Empty
        End If
        If Not IsMissing(Headers) Then
            pvAssignVariant m_vPendingHeaders, Headers
        Else
            m_vPendingHeaders = Empty
        End If
        Exit Sub
    End If
    If Not pvEnsureInitialized() Then
        Exit Sub
    End If

    If Not IsMissing(Headers) Then
        If Not IsEmpty(Headers) And Not IsNull(Headers) And Not IsObject(Headers) Then
            sHeaders = CStr(Headers)
            If LenB(sHeaders) <> 0 Then
                sHeaders = Replace$(sHeaders, vbCrLf, vbLf)
                sHeaders = Replace$(sHeaders, vbLf, vbCrLf)
                bHasHeaders = True
            End If
        End If
    End If

    If Not IsMissing(PostData) Then
        Set oStream = pvVariantToStream(PostData, bHasPost)
    End If

    If bHasPost Or bHasHeaders Then
        sMethod = IIf(bHasPost, "POST", "GET")
        Call m_oWebView.NavigateWithWebResourceRequest(URL, sMethod, sHeaders, oStream, 0)
    Else
        Call m_oWebView.Navigate(URL, 0)
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub Navigate2( _
        URL As Variant, _
        Optional Flags As Variant, _
        Optional TargetFrameName As Variant, _
        Optional PostData As Variant, _
        Optional Headers As Variant)
    Dim sURL As String

    On Error GoTo EH
    If IsEmpty(URL) Or IsNull(URL) Or IsObject(URL) Then
        Exit Sub
    End If
    sURL = CStr(URL)
    Call Navigate(sURL, Flags, TargetFrameName, PostData, Headers)
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub GoBack()
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.GoBack
    End If
End Sub

Public Sub GoForward()
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.GoForward
    End If
End Sub

Public Sub GoHome()
    Dim sTarget As String

    sTarget = IIf(LenB(m_sHomeURL) <> 0, m_sHomeURL, "about:blank")
    Navigate sTarget
End Sub

Public Sub Refresh()
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.Reload
    End If
End Sub

Public Sub Refresh2(Optional Level As Variant)
    Dim lLevel As Long

    On Error GoTo EH
    If Not m_bInitialized Or m_oWebView Is Nothing Then
        Exit Sub
    End If
    If Not IsMissing(Level) Then
        If Not IsEmpty(Level) And Not IsNull(Level) Then
            If IsNumeric(Level) Then
                lLevel = CLng(Level)
            End If
        End If
    End If
    If lLevel = REFRESH_COMPLETELY Then
        Call m_oWebView.CallDevToolsProtocolMethod("Page.reload", "{""ignoreCache"":true}")
    Else
        m_oWebView.Reload
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
    On Error Resume Next
    m_oWebView.Reload
End Sub

Public Sub Stop_()
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.Stop_
    End If
End Sub

Public Sub ExecWB( _
        ByVal cmdID As OLECMDID, _
        Optional ByVal cmdexecopt As OLECMDEXECOPT = OLECMDEXECOPT_DODEFAULT, _
        Optional pvaIn As Variant, _
        Optional pvaOut As Variant)
    On Error GoTo EH
    If Not pvEnsureInitialized() Then
        Exit Sub
    End If

    Select Case cmdID
    Case OLECMDID_PRINT, OLECMDID_PRINTPREVIEW
        If cmdexecopt = OLECMDEXECOPT_DONTPROMPTUSER Then
            ShowPrintUI wbPrintDialogBrowser
        Else
            ShowPrintUI wbPrintDialogSystem
        End If
    Case OLECMDID_CUT
        m_oWebView.ExecuteScript "document.execCommand('cut');"
    Case OLECMDID_COPY
        m_oWebView.ExecuteScript "document.execCommand('copy');"
    Case OLECMDID_PASTE
        m_oWebView.ExecuteScript "document.execCommand('paste');"
    Case OLECMDID_SELECTALL
        m_oWebView.ExecuteScript "document.execCommand('selectAll');"
    Case OLECMDID_REFRESH
        Refresh
    Case OLECMDID_STOP
        Stop_
    Case OLECMDID_FIND
        If Not IsMissing(pvaIn) Then
            If Not IsEmpty(pvaIn) And Not IsNull(pvaIn) And Not IsObject(pvaIn) Then
                If LenB(CStr(pvaIn)) <> 0 Then
                    Call FindText(CStr(pvaIn))
                End If
            End If
        End If
    Case OLECMDID_OPTICAL_ZOOM
        If IsMissing(pvaIn) Or IsEmpty(pvaIn) Or IsNull(pvaIn) Then
            pvaOut = CLng(ZoomFactor * 100#)
        ElseIf IsNumeric(pvaIn) Then
            If CDbl(pvaIn) > 0 Then
                ZoomFactor = CDbl(pvaIn) / 100#
                If Not IsMissing(pvaOut) Then
                    pvaOut = CLng(ZoomFactor * 100#)
                End If
            End If
        End If
    End Select
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

'=========================================================================
' Modern WebView2 Navigation & Content Helpers
'=========================================================================

Public Function NavigateSync(ByVal URL As String, Optional ByVal TimeoutSeconds As Double = 8) As Boolean
    Dim vResult As Variant

    On Error GoTo EH
    m_sLastError = vbNullString
    If LenB(URL) = 0 Then
        Exit Function
    End If
    If TimeoutSeconds < 0 Then TimeoutSeconds = 0
    If Not pvEnsureInitialized() Then
        Exit Function
    End If
    vResult = m_oWebView.Navigate(URL, TimeoutSeconds)
    If IsNumeric(vResult) Then
        NavigateSync = (CLng(vResult) = 1)
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function NavigateToString(ByVal HTML As String, Optional ByVal TimeoutSeconds As Double = 0) As Boolean
    Dim vResult As Variant

    On Error GoTo EH
    m_sLastError = vbNullString
    If TimeoutSeconds < 0 Then TimeoutSeconds = 0
    If Not pvEnsureInitialized() Then
        Exit Function
    End If
    vResult = m_oWebView.NavigateToString(HTML, TimeoutSeconds)
    If IsNumeric(vResult) Then
        NavigateToString = (CLng(vResult) = 1)
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Property Get DocumentHTML() As String
    Dim vRes As Variant

    On Error GoTo EH
    If Not m_bInitialized Or m_oWebView Is Nothing Then
        Exit Property
    End If
    vRes = m_oWebView.jsProp("(function(){try{return document.documentElement?document.documentElement.outerHTML:'';}catch(e){return '';}})()")
    If Not IsEmpty(vRes) And Not IsNull(vRes) And Not IsObject(vRes) Then
        DocumentHTML = CStr(vRes)
    End If
    Exit Property
EH:
    m_sLastError = Err.Description
End Property

Public Property Get DocumentText() As String
    Dim vRes As Variant

    On Error GoTo EH
    If Not m_bInitialized Or m_oWebView Is Nothing Then
        Exit Property
    End If
    vRes = m_oWebView.jsProp("(function(){try{return document.body?document.body.innerText:'';}catch(e){return '';}})()")
    If Not IsEmpty(vRes) And Not IsNull(vRes) And Not IsObject(vRes) Then
        DocumentText = CStr(vRes)
    End If
    Exit Property
EH:
    m_sLastError = Err.Description
End Property

Public Function GetElementValue(ByVal CssSelector As String) As String
    Dim sJs     As String
    Dim vRes    As Variant

    On Error GoTo EH
    If Not m_bInitialized Or m_oWebView Is Nothing Or LenB(CssSelector) = 0 Then
        Exit Function
    End If
    sJs = "(function(s){try{var e=document.querySelector(s);if(!e)return '';return ('value' in e)?String(e.value):String(e.textContent||'');}catch(ex){return '';}})(" & pvEscapeJsString(CssSelector) & ")"
    vRes = m_oWebView.jsProp(sJs)
    If Not IsEmpty(vRes) And Not IsNull(vRes) And Not IsObject(vRes) Then
        GetElementValue = CStr(vRes)
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function SetElementValue(ByVal CssSelector As String, ByVal Value As String) As Boolean
    Dim sJs     As String
    Dim vRes    As Variant

    On Error GoTo EH
    If Not m_bInitialized Or m_oWebView Is Nothing Or LenB(CssSelector) = 0 Then
        Exit Function
    End If
    sJs = "(function(s,v){try{var e=document.querySelector(s);if(!e)return false;" & _
          "if('value' in e){e.value=v;e.dispatchEvent(new Event('input',{bubbles:true}));e.dispatchEvent(new Event('change',{bubbles:true}));}" & _
          "else{e.textContent=v;}return true;}catch(ex){return false;}})(" & pvEscapeJsString(CssSelector) & "," & pvEscapeJsString(Value) & ")"
    vRes = m_oWebView.jsProp(sJs)
    If VarType(vRes) = vbBoolean Then
        SetElementValue = vRes
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function ClickElement(ByVal CssSelector As String) As Boolean
    Dim sJs     As String
    Dim vRes    As Variant

    On Error GoTo EH
    If Not m_bInitialized Or m_oWebView Is Nothing Or LenB(CssSelector) = 0 Then
        Exit Function
    End If
    sJs = "(function(s){try{var e=document.querySelector(s);if(e){e.click();return true;}return false;}catch(ex){return false;}})(" & pvEscapeJsString(CssSelector) & ")"
    vRes = m_oWebView.jsProp(sJs)
    If VarType(vRes) = vbBoolean Then
        ClickElement = vRes
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Sub InjectCSS(ByVal CssCode As String)
    Dim sJs As String

    On Error GoTo EH
    If LenB(CssCode) = 0 Then
        Exit Sub
    End If
    If Not pvEnsureInitialized() Then
        Exit Sub
    End If
    sJs = "(function(c){try{var p=document.head||document.documentElement;if(!p)return;var s=document.createElement('style');s.textContent=c;p.appendChild(s);}catch(ex){}})(" & pvEscapeJsString(CssCode) & ");"
    m_oWebView.ExecuteScript sJs
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub ScrollTo(ByVal X As Long, ByVal Y As Long)
    On Error GoTo EH
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.ExecuteScript "window.scrollTo(" & X & "," & Y & ");"
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub ScrollToBottom()
    On Error GoTo EH
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.ExecuteScript "window.scrollTo(0, Math.max(document.body ? document.body.scrollHeight : 0, document.documentElement ? document.documentElement.scrollHeight : 0));"
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Function FindText(ByVal SearchText As String, Optional ByVal CaseSensitive As Boolean, Optional ByVal SearchBackwards As Boolean) As Boolean
    Dim sJs     As String
    Dim vRes    As Variant

    On Error GoTo EH
    If Not m_bInitialized Or m_oWebView Is Nothing Or LenB(SearchText) = 0 Then
        Exit Function
    End If
    sJs = "(function(t,c,b){try{return !!window.find(t,c,b,true);}catch(ex){return false;}})(" & _
          pvEscapeJsString(SearchText) & ", " & _
          IIf(CaseSensitive, "true", "false") & ", " & _
          IIf(SearchBackwards, "true", "false") & ")"
    vRes = m_oWebView.jsProp(sJs)
    If VarType(vRes) = vbBoolean Then
        FindText = vRes
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

'=========================================================================
' JavaScript Interop, Host Objects & Messaging
'=========================================================================

Public Sub ExecuteScript(ByVal jsCode As String)
    On Error GoTo EH
    If LenB(jsCode) = 0 Then
        Exit Sub
    End If
    If pvEnsureInitialized() Then
        m_oWebView.ExecuteScript jsCode
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub AddScriptToExecuteOnDocumentCreated(ByVal jsCode As String)
    On Error GoTo EH
    If LenB(jsCode) = 0 Then
        Exit Sub
    End If
    If pvEnsureInitialized() Then
        m_oWebView.AddScriptToExecuteOnDocumentCreated jsCode
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Function jsRun(ByVal FuncName As String, ParamArray P() As Variant) As Variant
    Dim lCount As Long

    lCount = UBound(P) - LBound(P) + 1
    If lCount > 10 Then
        Err.Raise 450, "WebBrowser.jsRun", "Too many arguments (max 10)"
    End If
    On Error GoTo EH
    If LenB(FuncName) = 0 Then
        Exit Function
    End If
    If Not pvEnsureInitialized() Then
        Exit Function
    End If
    Select Case lCount
    Case 0: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName)
    Case 1: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0))
    Case 2: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1))
    Case 3: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2))
    Case 4: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2), P(3))
    Case 5: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2), P(3), P(4))
    Case 6: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2), P(3), P(4), P(5))
    Case 7: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6))
    Case 8: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7))
    Case 9: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7), P(8))
    Case 10: pvAssignVariant jsRun, m_oWebView.jsRun(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7), P(8), P(9))
    End Select
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function jsRunAsync(ByVal FuncName As String, ParamArray P() As Variant) As Currency
    Dim lCount As Long

    lCount = UBound(P) - LBound(P) + 1
    If lCount > 10 Then
        Err.Raise 450, "WebBrowser.jsRunAsync", "Too many arguments (max 10)"
    End If
    On Error GoTo EH
    If LenB(FuncName) = 0 Then
        Exit Function
    End If
    If Not pvEnsureInitialized() Then
        Exit Function
    End If
    Select Case lCount
    Case 0: jsRunAsync = m_oWebView.jsRunAsync(FuncName)
    Case 1: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0))
    Case 2: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1))
    Case 3: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2))
    Case 4: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2), P(3))
    Case 5: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2), P(3), P(4))
    Case 6: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2), P(3), P(4), P(5))
    Case 7: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6))
    Case 8: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7))
    Case 9: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7), P(8))
    Case 10: jsRunAsync = m_oWebView.jsRunAsync(FuncName, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7), P(8), P(9))
    End Select
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function jsCallByName(ByVal Obj As Object, ByVal MethodName As String, ByVal CallType As VbCallType, ParamArray P() As Variant) As Variant
    Dim lCount As Long

    lCount = UBound(P) - LBound(P) + 1
    If lCount > 10 Then
        Err.Raise 450, "WebBrowser.jsCallByName", "Too many arguments (max 10)"
    End If
    On Error GoTo EH
    If Obj Is Nothing Or LenB(MethodName) = 0 Then
        Exit Function
    End If
    If Not pvEnsureInitialized() Then
        Exit Function
    End If
    Select Case lCount
    Case 0: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType)
    Case 1: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0))
    Case 2: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1))
    Case 3: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2))
    Case 4: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2), P(3))
    Case 5: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2), P(3), P(4))
    Case 6: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2), P(3), P(4), P(5))
    Case 7: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2), P(3), P(4), P(5), P(6))
    Case 8: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7))
    Case 9: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7), P(8))
    Case 10: pvAssignVariant jsCallByName, m_oWebView.jsCallByName(Obj, MethodName, CallType, P(0), P(1), P(2), P(3), P(4), P(5), P(6), P(7), P(8), P(9))
    End Select
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Property Get jsProp(ByVal PropName As String) As Variant
    On Error GoTo EH
    If LenB(PropName) = 0 Then
        Exit Property
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        pvAssignVariant jsProp, m_oWebView.jsProp(PropName)
    End If
    Exit Property
EH:
    m_sLastError = Err.Description
End Property

Public Property Let jsProp(ByVal PropName As String, ByVal RHS As Variant)
    On Error GoTo EH
    If LenB(PropName) = 0 Then
        Exit Property
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.jsProp(PropName) = RHS
    End If
    Exit Property
EH:
    m_sLastError = Err.Description
End Property

Public Property Get jsLastError() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        jsLastError = m_oWebView.jsLastError
    End If
End Property

Public Property Get jsCallTimeOutSeconds() As Double
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        jsCallTimeOutSeconds = m_oWebView.jsCallTimeOutSeconds
    Else
        jsCallTimeOutSeconds = m_dblJsTimeoutSeconds
    End If
End Property

Public Property Let jsCallTimeOutSeconds(ByVal dblValue As Double)
    If dblValue < 0 Then dblValue = 0
    m_dblJsTimeoutSeconds = dblValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.jsCallTimeOutSeconds = dblValue
        On Error GoTo 0
    End If
    PropertyChanged "jsCallTimeOutSeconds"
End Property

Public Sub AddObject(ByVal ObjName As String, Obj As Variant)
    On Error GoTo EH
    If LenB(ObjName) = 0 Or Not IsObject(Obj) Then
        Exit Sub
    End If
    If Obj Is Nothing Then
        Exit Sub
    End If
    If pvEnsureInitialized() Then
        m_oWebView.AddObject ObjName, Obj
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub RemoveObject(ByVal ObjName As String)
    On Error GoTo EH
    If LenB(ObjName) = 0 Then
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.RemoveObject ObjName
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub PostWebMessageAsString(ByVal sMessage As String)
    On Error GoTo EH
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.PostWebMessageAsString sMessage
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub PostWebMessageAsJson(ByVal sJson As String)
    On Error GoTo EH
    If LenB(sJson) = 0 Then
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.PostWebMessageAsJson sJson
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Function CallDevToolsProtocolMethod(ByVal MethodName As String, Optional ByVal ParamsAsJSON As String = "{}") As Variant
    On Error GoTo EH
    If LenB(MethodName) = 0 Then
        Exit Function
    End If
    If LenB(ParamsAsJSON) = 0 Then ParamsAsJSON = "{}"
    If pvEnsureInitialized() Then
        pvAssignVariant CallDevToolsProtocolMethod, m_oWebView.CallDevToolsProtocolMethod(MethodName, ParamsAsJSON)
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function CallDevToolsProtocolMethodForSession(ByVal SessionId As String, ByVal MethodName As String, Optional ByVal ParamsAsJSON As String = "{}") As Variant
    On Error GoTo EH
    If LenB(SessionId) = 0 Or LenB(MethodName) = 0 Then
        Exit Function
    End If
    If LenB(ParamsAsJSON) = 0 Then ParamsAsJSON = "{}"
    If pvEnsureInitialized() Then
        pvAssignVariant CallDevToolsProtocolMethodForSession, m_oWebView.CallDevToolsProtocolMethodForSession(SessionId, MethodName, ParamsAsJSON)
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

'=========================================================================
' Capture, PDF, Print, Cookies, Data, Virtual Hosts & Power
'=========================================================================

Public Function CapturePreview(Optional ByVal ImageFormat As WebBrowserImageFormat = wbImagePNG) As Byte()
    On Error GoTo EH
    If m_bInitialized And Not m_oWebView Is Nothing Then
        CapturePreview = m_oWebView.CapturePreview(CLng(ImageFormat))
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function SaveScreenshot(ByVal FilePath As String, Optional ByVal ImageFormat As WebBrowserImageFormat = wbImagePNG) As Boolean
    Dim baData()    As Byte
    Dim lLen        As Long
    Dim iFile       As Integer
    Dim bOpened     As Boolean

    m_sLastError = vbNullString
    If LenB(FilePath) = 0 Or InStr(FilePath, "*") > 0 Or InStr(FilePath, "?") > 0 Then
        m_sLastError = "Invalid screenshot file path."
        Exit Function
    End If
    On Error GoTo EH
    baData = CapturePreview(ImageFormat)
    On Error Resume Next
    lLen = UBound(baData) - LBound(baData) + 1
    If Err.Number <> 0 Or lLen <= 0 Then
        Err.Clear
        Exit Function
    End If
    Err.Clear
    On Error GoTo EH
    If LenB(Dir$(FilePath)) <> 0 Then
        Kill FilePath
    End If
    iFile = FreeFile
    Open FilePath For Binary Access Write As #iFile
    bOpened = True
    Put #iFile, , baData
    Close #iFile
    bOpened = False
    SaveScreenshot = True
    Exit Function
EH:
    m_sLastError = Err.Description
    If bOpened Then
        On Error Resume Next
        Close #iFile
    End If
End Function

Public Function PrintToPdf( _
        ByVal ResultFilePath As String, _
        Optional ByVal SecondsToWaitForPrintComplete As Double = 8, _
        Optional ByVal Landscape As Boolean, _
        Optional ByVal ScaleFactor As Double, _
        Optional ByVal PageWidth As Double, _
        Optional ByVal PageHeight As Double, _
        Optional ByVal MarginTop As Double = -1, _
        Optional ByVal MarginBottom As Double = -1, _
        Optional ByVal MarginLeft As Double = -1, _
        Optional ByVal MarginRight As Double = -1, _
        Optional ByVal ShouldPrintBackgrounds As Boolean, _
        Optional ByVal ShouldPrintSelectionOnly As Boolean, _
        Optional ByVal ShouldPrintHeaderAndFooter As Boolean = True, _
        Optional ByVal HeaderTitle As String, _
        Optional ByVal FooterUri As String) As Boolean
    Dim vRes As Variant

    On Error GoTo EH
    If SecondsToWaitForPrintComplete < 0 Then SecondsToWaitForPrintComplete = 0
    If LenB(ResultFilePath) = 0 Or Not m_bInitialized Or m_oWebView Is Nothing Then
        Exit Function
    End If
    vRes = m_oWebView.PrintToPdf(ResultFilePath, SecondsToWaitForPrintComplete, Landscape, ScaleFactor, _
                                 PageWidth, PageHeight, MarginTop, MarginBottom, MarginLeft, MarginRight, _
                                 ShouldPrintBackgrounds, ShouldPrintSelectionOnly, ShouldPrintHeaderAndFooter, _
                                 HeaderTitle, FooterUri)
    If VarType(vRes) = vbBoolean Then
        PrintToPdf = vRes
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function PrintToPdfStream( _
        Optional ByVal SecondsToWaitForPrintComplete As Double = 8, _
        Optional ByVal Landscape As Boolean, _
        Optional ByVal ScaleFactor As Double, _
        Optional ByVal PageWidth As Double, _
        Optional ByVal PageHeight As Double, _
        Optional ByVal MarginTop As Double = -1, _
        Optional ByVal MarginBottom As Double = -1, _
        Optional ByVal MarginLeft As Double = -1, _
        Optional ByVal MarginRight As Double = -1, _
        Optional ByVal ShouldPrintBackgrounds As Boolean, _
        Optional ByVal ShouldPrintSelectionOnly As Boolean, _
        Optional ByVal ShouldPrintHeaderAndFooter As Boolean = True, _
        Optional ByVal HeaderTitle As String, _
        Optional ByVal FooterUri As String) As Byte()
    On Error GoTo EH
    If SecondsToWaitForPrintComplete < 0 Then SecondsToWaitForPrintComplete = 0
    If Not m_bInitialized Or m_oWebView Is Nothing Then
        Exit Function
    End If
    PrintToPdfStream = m_oWebView.PrintToPdfStream(SecondsToWaitForPrintComplete, Landscape, ScaleFactor, _
                                                   PageWidth, PageHeight, MarginTop, MarginBottom, MarginLeft, MarginRight, _
                                                   ShouldPrintBackgrounds, ShouldPrintSelectionOnly, ShouldPrintHeaderAndFooter, _
                                                   HeaderTitle, FooterUri)
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Sub ShowPrintUI(Optional ByVal DialogKind As WebBrowserPrintDialogKind = wbPrintDialogBrowser)
    On Error GoTo EH
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.ShowPrintUI CLng(DialogKind)
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Function GetCookies(Optional ByVal URI As String, Optional ByVal SecondsToWaitForComplete As Double = 8) As Collection
    On Error GoTo EH
    If SecondsToWaitForComplete < 0 Then SecondsToWaitForComplete = 0
    If m_bInitialized And Not m_oWebView Is Nothing Then
        Set GetCookies = m_oWebView.GetCookies(URI, SecondsToWaitForComplete)
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Sub AddOrUpdateCookie( _
        ByVal Name As String, _
        ByVal Value As String, _
        ByVal Domain As String, _
        Optional ByVal Path As String = "/", _
        Optional ByVal Expires As Date, _
        Optional ByVal IsSecure As Boolean, _
        Optional ByVal IsHttpOnly As Boolean, _
        Optional ByVal SameSite As WebBrowserCookieSameSite = wbSameSiteLax)
    On Error GoTo EH
    If LenB(Name) = 0 Or LenB(Domain) = 0 Then
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.AddOrUpdateCookie Name, Value, Domain, Path, Expires, IsSecure, IsHttpOnly, CLng(SameSite)
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub DeleteCookies(ByVal Name As String, ByVal URI As String)
    On Error GoTo EH
    If LenB(Name) = 0 Or LenB(URI) = 0 Then
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.DeleteCookies Name, URI
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub DeleteAllCookies()
    On Error GoTo EH
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.DeleteAllCookies
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Function ClearBrowsingData(ByVal DataKinds As WebBrowserBrowsingDataKinds, Optional ByVal SecondsToWaitForComplete As Double = 8) As Boolean
    Dim vRes As Variant

    On Error GoTo EH
    If SecondsToWaitForComplete < 0 Then SecondsToWaitForComplete = 0
    If m_bInitialized And Not m_oWebView Is Nothing Then
        vRes = m_oWebView.ClearBrowsingData(CLng(DataKinds), SecondsToWaitForComplete)
        If VarType(vRes) = vbBoolean Then
            ClearBrowsingData = vRes
        End If
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Function ClearBrowsingDataAll(Optional ByVal SecondsToWaitForComplete As Double = 8) As Boolean
    Dim vRes As Variant

    On Error GoTo EH
    If SecondsToWaitForComplete < 0 Then SecondsToWaitForComplete = 0
    If m_bInitialized And Not m_oWebView Is Nothing Then
        vRes = m_oWebView.ClearBrowsingDataAll(SecondsToWaitForComplete)
        If VarType(vRes) = vbBoolean Then
            ClearBrowsingDataAll = vRes
        End If
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Sub SetVirtualHostNameToFolderMapping( _
        ByVal HostName As String, _
        ByVal FolderPath As String, _
        Optional ByVal AccessKind As WebBrowserHostResourceAccess = wbHostAccessDeny)
    On Error GoTo EH
    If LenB(HostName) = 0 Or LenB(FolderPath) = 0 Then
        Exit Sub
    End If
    If pvEnsureInitialized() Then
        m_oWebView.SetVirtualHostNameToFolderMapping HostName, FolderPath, CLng(AccessKind)
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub ClearVirtualHostNameToFolderMapping(ByVal HostName As String)
    On Error GoTo EH
    If LenB(HostName) = 0 Then
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.ClearVirtualHostNameToFolderMapping HostName
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub AddWebResourceRequestedFilter(ByVal FilterURI As String, Optional ByVal FilterContext As Long = 0)
    On Error GoTo EH
    If LenB(FilterURI) = 0 Then
        Exit Sub
    End If
    If pvEnsureInitialized() Then
        m_oWebView.AddWebResourceRequestedFilter FilterURI, FilterContext
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Sub RemoveWebResourceRequestedFilter(ByVal FilterURI As String, Optional ByVal FilterContext As Long = 0)
    On Error GoTo EH
    If LenB(FilterURI) = 0 Then
        Exit Sub
    End If
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.RemoveWebResourceRequestedFilter FilterURI, FilterContext
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Function TrySuspend(Optional ByVal SecondsToWaitForComplete As Double = 8) As Boolean
    Dim vRes As Variant

    On Error GoTo EH
    If SecondsToWaitForComplete < 0 Then SecondsToWaitForComplete = 0
    If m_bInitialized And Not m_oWebView Is Nothing Then
        vRes = m_oWebView.TrySuspend(SecondsToWaitForComplete)
        If VarType(vRes) = vbBoolean Then
            TrySuspend = vRes
        End If
    End If
    Exit Function
EH:
    m_sLastError = Err.Description
End Function

Public Sub ResumeFromSuspend()
    On Error GoTo EH
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.ResumeFromSuspend
    End If
    Exit Sub
EH:
    m_sLastError = Err.Description
End Sub

Public Property Get IsSuspended() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsSuspended = m_oWebView.IsSuspended
    End If
End Property

Public Sub OpenDevToolsWindow()
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.OpenDevToolsWindow
    End If
End Sub

Public Sub OpenTaskManagerWindow()
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.OpenTaskManagerWindow
    End If
End Sub

Public Sub OpenDefaultDownloadDialog()
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.OpenDefaultDownloadDialog
    End If
End Sub

Public Sub CloseDefaultDownloadDialog()
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        m_oWebView.CloseDefaultDownloadDialog
    End If
End Sub

'=========================================================================
' Design-Time & Runtime Configuration Properties
'=========================================================================

Public Property Get AutoInit() As Boolean
    AutoInit = m_bAutoInit
End Property

Public Property Let AutoInit(ByVal bValue As Boolean)
    m_bAutoInit = bValue
    PropertyChanged "AutoInit"
End Property

Public Property Get HomeURL() As String
    HomeURL = m_sHomeURL
End Property

Public Property Let HomeURL(ByVal sValue As String)
    m_sHomeURL = sValue
    PropertyChanged "HomeURL"
End Property

Public Property Get UserDataFolder() As String
    UserDataFolder = m_sUserDataFolder
End Property

Public Property Let UserDataFolder(ByVal sValue As String)
    m_sUserDataFolder = sValue
    PropertyChanged "UserDataFolder"
End Property

Public Property Get AdditionalBrowserArguments() As String
    AdditionalBrowserArguments = m_sAdditionalBrowserArgs
End Property

Public Property Let AdditionalBrowserArguments(ByVal sValue As String)
    m_sAdditionalBrowserArgs = sValue
    PropertyChanged "AdditionalBrowserArguments"
End Property

Public Property Get InitTimeoutSeconds() As Double
    InitTimeoutSeconds = m_dblInitTimeoutSeconds
End Property

Public Property Let InitTimeoutSeconds(ByVal dblValue As Double)
    If dblValue <= 0 Then
        Exit Property
    End If
    m_dblInitTimeoutSeconds = dblValue
    PropertyChanged "InitTimeoutSeconds"
End Property

Public Property Get ContextMenuEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        ContextMenuEnabled = m_oWebView.AreDefaultContextMenusEnabled
    Else
        ContextMenuEnabled = m_bContextMenuEnabled
    End If
End Property

Public Property Let ContextMenuEnabled(ByVal bValue As Boolean)
    m_bContextMenuEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.AreDefaultContextMenusEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "ContextMenuEnabled"
End Property

Public Property Get DevToolsEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        DevToolsEnabled = m_oWebView.AreDevToolsEnabled
    Else
        DevToolsEnabled = m_bDevToolsEnabled
    End If
End Property

Public Property Let DevToolsEnabled(ByVal bValue As Boolean)
    m_bDevToolsEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.AreDevToolsEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "DevToolsEnabled"
End Property

Public Property Get ScriptEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        ScriptEnabled = m_oWebView.IsScriptEnabled
    Else
        ScriptEnabled = m_bScriptEnabled
    End If
End Property

Public Property Let ScriptEnabled(ByVal bValue As Boolean)
    m_bScriptEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsScriptEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "ScriptEnabled"
End Property

Public Property Get StatusBarEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        StatusBarEnabled = m_oWebView.IsStatusBarEnabled
    Else
        StatusBarEnabled = m_bStatusBarEnabled
    End If
End Property

Public Property Let StatusBarEnabled(ByVal bValue As Boolean)
    m_bStatusBarEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsStatusBarEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "StatusBarEnabled"
End Property

Public Property Get ZoomFactor() As Double
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        ZoomFactor = m_oWebView.ZoomFactor
    Else
        ZoomFactor = m_dblZoomFactor
    End If
End Property

Public Property Let ZoomFactor(ByVal dblValue As Double)
    If dblValue <= 0 Then
        Exit Property
    End If
    m_dblZoomFactor = dblValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.ZoomFactor = dblValue
        On Error GoTo 0
    End If
    PropertyChanged "ZoomFactor"
End Property

Public Property Get PreferredColorScheme() As WebBrowserColorScheme
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        PreferredColorScheme = m_oWebView.PreferredColorScheme
    Else
        PreferredColorScheme = m_eColorScheme
    End If
End Property

Public Property Let PreferredColorScheme(ByVal eValue As WebBrowserColorScheme)
    If eValue < wbColorSchemeAuto Or eValue > wbColorSchemeDark Then
        Exit Property
    End If
    m_eColorScheme = eValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.PreferredColorScheme = CLng(eValue)
        On Error GoTo 0
    End If
    PropertyChanged "PreferredColorScheme"
End Property

Public Property Get UserAgent() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        UserAgent = m_oWebView.UserAgent
    Else
        UserAgent = m_sUserAgent
    End If
End Property

Public Property Let UserAgent(ByVal sValue As String)
    m_sUserAgent = sValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        If LenB(sValue) <> 0 Then
            On Error Resume Next
            m_oWebView.UserAgent = sValue
            On Error GoTo 0
        End If
    End If
    PropertyChanged "UserAgent"
End Property

Public Property Get IsMuted() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsMuted = m_oWebView.IsMuted
    Else
        IsMuted = m_bIsMuted
    End If
End Property

Public Property Let IsMuted(ByVal bValue As Boolean)
    m_bIsMuted = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsMuted = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsMuted"
End Property

Public Property Get IsDocumentPlayingAudio() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsDocumentPlayingAudio = m_oWebView.IsDocumentPlayingAudio
    End If
End Property

Public Property Get ContainsFullScreenElement() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        ContainsFullScreenElement = m_oWebView.ContainsFullScreenElement
    End If
End Property

Public Property Get BrowserVersion() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        BrowserVersion = m_oWebView.BrowserVersion
    End If
End Property

Public Property Get BrowserProcessId() As Long
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        BrowserProcessId = m_oWebView.BrowserProcessId
    End If
End Property

Public Property Get ProfileName() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        ProfileName = m_oWebView.ProfileName
    End If
End Property

Public Property Get ProfilePath() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        ProfilePath = m_oWebView.ProfilePath
    End If
End Property

Public Property Get DefaultDownloadFolderPath() As String
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        DefaultDownloadFolderPath = m_oWebView.DefaultDownloadFolderPath
    Else
        DefaultDownloadFolderPath = m_sDefaultDownloadFolder
    End If
End Property

Public Property Let DefaultDownloadFolderPath(ByVal sValue As String)
    m_sDefaultDownloadFolder = sValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        If LenB(sValue) <> 0 Then
            On Error Resume Next
            m_oWebView.DefaultDownloadFolderPath = sValue
            On Error GoTo 0
        End If
    End If
    PropertyChanged "DefaultDownloadFolderPath"
End Property

Public Property Get IsZoomControlEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsZoomControlEnabled = m_oWebView.IsZoomControlEnabled
    Else
        IsZoomControlEnabled = m_bIsZoomControlEnabled
    End If
End Property

Public Property Let IsZoomControlEnabled(ByVal bValue As Boolean)
    m_bIsZoomControlEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsZoomControlEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsZoomControlEnabled"
End Property

Public Property Get IsPinchZoomEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsPinchZoomEnabled = m_oWebView.IsPinchZoomEnabled
    Else
        IsPinchZoomEnabled = m_bIsPinchZoomEnabled
    End If
End Property

Public Property Let IsPinchZoomEnabled(ByVal bValue As Boolean)
    m_bIsPinchZoomEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsPinchZoomEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsPinchZoomEnabled"
End Property

Public Property Get IsSwipeNavigationEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsSwipeNavigationEnabled = m_oWebView.IsSwipeNavigationEnabled
    Else
        IsSwipeNavigationEnabled = m_bIsSwipeNavEnabled
    End If
End Property

Public Property Let IsSwipeNavigationEnabled(ByVal bValue As Boolean)
    m_bIsSwipeNavEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsSwipeNavigationEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsSwipeNavigationEnabled"
End Property

Public Property Get IsBuiltInErrorPageEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsBuiltInErrorPageEnabled = m_oWebView.IsBuiltInErrorPageEnabled
    Else
        IsBuiltInErrorPageEnabled = m_bIsBuiltInErrorEnabled
    End If
End Property

Public Property Let IsBuiltInErrorPageEnabled(ByVal bValue As Boolean)
    m_bIsBuiltInErrorEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsBuiltInErrorPageEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsBuiltInErrorPageEnabled"
End Property

Public Property Get AreBrowserAcceleratorKeysEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        AreBrowserAcceleratorKeysEnabled = m_oWebView.AreBrowserAcceleratorKeysEnabled
    Else
        AreBrowserAcceleratorKeysEnabled = m_bAreAccelKeysEnabled
    End If
End Property

Public Property Let AreBrowserAcceleratorKeysEnabled(ByVal bValue As Boolean)
    m_bAreAccelKeysEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.AreBrowserAcceleratorKeysEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "AreBrowserAcceleratorKeysEnabled"
End Property

Public Property Get IsPasswordAutosaveEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsPasswordAutosaveEnabled = m_oWebView.IsPasswordAutosaveEnabled
    Else
        IsPasswordAutosaveEnabled = m_bIsPasswordAutosave
    End If
End Property

Public Property Let IsPasswordAutosaveEnabled(ByVal bValue As Boolean)
    m_bIsPasswordAutosave = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsPasswordAutosaveEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsPasswordAutosaveEnabled"
End Property

Public Property Get IsGeneralAutofillEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsGeneralAutofillEnabled = m_oWebView.IsGeneralAutofillEnabled
    Else
        IsGeneralAutofillEnabled = m_bIsGeneralAutofill
    End If
End Property

Public Property Let IsGeneralAutofillEnabled(ByVal bValue As Boolean)
    m_bIsGeneralAutofill = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsGeneralAutofillEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsGeneralAutofillEnabled"
End Property

Public Property Get AreHostObjectsAllowed() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        AreHostObjectsAllowed = m_oWebView.AreHostObjectsAllowed
    Else
        AreHostObjectsAllowed = m_bAreHostObjectsAllowed
    End If
End Property

Public Property Let AreHostObjectsAllowed(ByVal bValue As Boolean)
    m_bAreHostObjectsAllowed = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.AreHostObjectsAllowed = bValue
        On Error GoTo 0
    End If
    PropertyChanged "AreHostObjectsAllowed"
End Property

Public Property Get IsWebMessageEnabled() As Boolean
    On Error Resume Next
    If m_bInitialized And Not m_oWebView Is Nothing Then
        IsWebMessageEnabled = m_oWebView.IsWebMessageEnabled
    Else
        IsWebMessageEnabled = m_bIsWebMessageEnabled
    End If
End Property

Public Property Let IsWebMessageEnabled(ByVal bValue As Boolean)
    m_bIsWebMessageEnabled = bValue
    If m_bInitialized And Not m_oWebView Is Nothing Then
        On Error Resume Next
        m_oWebView.IsWebMessageEnabled = bValue
        On Error GoTo 0
    End If
    PropertyChanged "IsWebMessageEnabled"
End Property

'=========================================================================
' cWebView2 Event Sinks -> Control Events
'=========================================================================

Private Sub m_oWebView_NavigationStarting(ByVal IsUserInitiated As Boolean, ByVal IsRedirected As Boolean, ByVal URI As String, Cancel As Boolean)
    Dim vURL        As Variant
    Dim vFlags      As Variant
    Dim vFrame      As Variant
    Dim vPostData   As Variant
    Dim vHeaders    As Variant

    vURL = URI
    vFlags = 0&
    vFrame = vbNullString
    vPostData = Empty
    vHeaders = vbNullString

    RaiseEvent BeforeNavigate2(Me, vURL, vFlags, vFrame, vPostData, vHeaders, Cancel)
    If Not Cancel Then
        m_bBusy = True
        m_eReadyState = READYSTATE_LOADING
        m_sCurrentURL = URI
    End If
End Sub

Private Sub m_oWebView_ContentLoading(ByVal IsErrorPage As Boolean)
    Dim vURL As Variant

    If m_oWebView Is Nothing Then
        Exit Sub
    End If
    m_eReadyState = READYSTATE_LOADED
    On Error Resume Next
    vURL = m_oWebView.DocumentURL
    On Error GoTo 0
    If LenB(CStr(vURL)) = 0 Then
        vURL = m_sCurrentURL
    Else
        m_sCurrentURL = CStr(vURL)
    End If
    RaiseEvent NavigateComplete2(Me, vURL)
End Sub

Private Sub m_oWebView_DOMContentLoaded()
    m_eReadyState = READYSTATE_INTERACTIVE
    RaiseEvent DOMContentLoaded
End Sub

Private Sub m_oWebView_NavigationCompleted(ByVal IsSuccess As Boolean, ByVal WebErrorStatus As Long)
    Dim vURL    As Variant
    Dim vFrame  As Variant
    Dim vStatus As Variant
    Dim bCancel As Boolean

    If m_oWebView Is Nothing Then
        Exit Sub
    End If
    m_bBusy = False
    m_eReadyState = READYSTATE_COMPLETE
    On Error Resume Next
    vURL = m_oWebView.DocumentURL
    On Error GoTo 0
    If LenB(CStr(vURL)) = 0 Then
        vURL = m_sCurrentURL
    Else
        m_sCurrentURL = CStr(vURL)
    End If

    If Not IsSuccess Then
        vFrame = vbNullString
        vStatus = WebErrorStatus
        RaiseEvent NavigateError(Me, vURL, vFrame, vStatus, bCancel)
    End If
    pvSyncCommandStates
End Sub

Private Sub m_oWebView_DocumentComplete()
    Dim vURL As Variant

    If m_oWebView Is Nothing Then
        Exit Sub
    End If
    On Error Resume Next
    vURL = m_oWebView.DocumentURL
    On Error GoTo 0
    If LenB(CStr(vURL)) = 0 Then
        vURL = m_sCurrentURL
    End If
    RaiseEvent DocumentComplete(Me, vURL)
End Sub

Private Sub m_oWebView_HistoryChanged()
    pvSyncCommandStates
End Sub

Private Sub m_oWebView_TitleChanged(ByVal Text As String)
    RaiseEvent TitleChange(Text)
End Sub

Private Sub m_oWebView_StatusBarTextChanged(ByVal Text As String)
    RaiseEvent StatusTextChange(Text)
End Sub

Private Sub m_oWebView_WindowCloseRequested()
    Dim bCancel As Boolean

    RaiseEvent WindowClosing(False, bCancel)
End Sub

Private Sub m_oWebView_NewWindowRequested(ByVal IsUserInitiated As Boolean, IsHandled As Boolean, ByVal URI As String, NewWindowFeatures As Collection)
    RaiseEvent NewWindowRequested(URI, IsUserInitiated, IsHandled)
End Sub

Private Sub m_oWebView_JSMessage(ByVal sMsg As String, ByVal sMsgContent As String, oJSONContent As Collection)
    RaiseEvent JSMessage(sMsg, sMsgContent, oJSONContent)
End Sub

Private Sub m_oWebView_JSAsyncResult(Result As Variant, ByVal Token As Currency, ByVal ErrString As String)
    RaiseEvent JSAsyncResult(Result, Token, ErrString)
End Sub

Private Sub m_oWebView_ScriptDialogOpening(ByVal ScriptDialogKind As eWebView2ScriptDialogKind, Accept As Boolean, ResultText As String, ByVal URI As String, ByVal Message As String, ByVal DefaultText As String)
    RaiseEvent ScriptDialogOpening(CLng(ScriptDialogKind), Accept, ResultText, URI, Message, DefaultText)
End Sub

Private Sub m_oWebView_PermissionRequested(ByVal IsUserInitiated As Boolean, State As eWebView2PermissionState, ByVal URI As String, ByVal PermissionKind As eWebView2PermissionKind)
    Dim lState As Long

    lState = CLng(State)
    RaiseEvent PermissionRequested(IsUserInitiated, lState, URI, CLng(PermissionKind))
    State = lState
End Sub

Private Sub m_oWebView_DownloadStarting(ByVal URI As String, ByVal MimeType As String, ByVal LocalSuggestedPath As String, ByVal LocalSuggestedFile As String, CancelBrowserDialog As Boolean, CancelDownloadOp As Boolean, NewLocalFilePath As String)
    RaiseEvent DownloadStarting(URI, MimeType, LocalSuggestedPath, LocalSuggestedFile, CancelBrowserDialog, CancelDownloadOp, NewLocalFilePath)
End Sub

Private Sub m_oWebView_ContextMenuRequested(ByVal PageURI As String, ByVal LinkURI As String, ByVal SelectionText As String, ByVal ScreenX As Long, ByVal ScreenY As Long, Handled As Boolean)
    RaiseEvent ContextMenuRequested(PageURI, LinkURI, SelectionText, ScreenX, ScreenY, Handled)
End Sub

Private Sub m_oWebView_BasicAuthenticationRequested(ByVal URI As String, ByVal Challenge As String, UserName As String, Password As String, Cancel As Boolean)
    RaiseEvent BasicAuthenticationRequested(URI, Challenge, UserName, Password, Cancel)
End Sub

Private Sub m_oWebView_WebResourceRequested(ByVal URI As String, ByVal FilterType As eWebView2ResourceFilter, Permit As eWebView2PermissionState)
    Dim lPermit As Long

    lPermit = CLng(Permit)
    RaiseEvent WebResourceRequested(URI, CLng(FilterType), lPermit)
    Permit = lPermit
End Sub

Private Sub m_oWebView_WebResourceResponseReceived(ByVal ReqURI As String, ByVal ReqMethod As String, ByVal RespStatus As Long, ByVal RespReasonPhrase As String, RespHeaders As Collection)
    RaiseEvent WebResourceResponseReceived(ReqURI, ReqMethod, RespStatus, RespReasonPhrase, RespHeaders)
End Sub

Private Sub m_oWebView_ZoomFactorChanged()
    On Error Resume Next
    If Not m_oWebView Is Nothing Then
        If m_oWebView.ZoomFactor > 0 Then
            m_dblZoomFactor = m_oWebView.ZoomFactor
        End If
    End If
    On Error GoTo 0
    RaiseEvent ZoomFactorChanged
End Sub

Private Sub m_oWebView_ContainsFullScreenElementChanged()
    RaiseEvent ContainsFullScreenElementChanged
End Sub

Private Sub m_oWebView_ProcessFailed()
    m_bBusy = False
    m_eReadyState = READYSTATE_UNINITIALIZED
    m_sLastError = "WebView2 browser process failed."
    RaiseEvent ProcessFailed
End Sub

'=========================================================================
' Private Helpers
'=========================================================================

Private Sub pvSetDefaultProps()
    m_eReadyState = READYSTATE_UNINITIALIZED
    m_bAutoInit = True
    m_sHomeURL = "about:blank"
    m_dblInitTimeoutSeconds = 10#
    m_bSilent = False
    m_bContextMenuEnabled = True
    m_bDevToolsEnabled = True
    m_bScriptEnabled = True
    m_bStatusBarEnabled = True
    m_dblZoomFactor = 1#
    m_eColorScheme = wbColorSchemeAuto
    m_bIsMuted = False
    m_bIsZoomControlEnabled = True
    m_bIsPinchZoomEnabled = True
    m_bIsSwipeNavEnabled = True
    m_bIsBuiltInErrorEnabled = True
    m_bAreAccelKeysEnabled = True
    m_bIsPasswordAutosave = False
    m_bIsGeneralAutofill = True
    m_bAreHostObjectsAllowed = True
    m_bIsWebMessageEnabled = True
    m_dblJsTimeoutSeconds = 8#
End Sub

Private Sub pvApplyAllSettings()
    If m_oWebView Is Nothing Then
        Exit Sub
    End If
    On Error Resume Next
    m_oWebView.AreDefaultScriptDialogsEnabled = Not m_bSilent
    m_oWebView.AreDefaultContextMenusEnabled = m_bContextMenuEnabled
    m_oWebView.AreDevToolsEnabled = m_bDevToolsEnabled
    m_oWebView.IsScriptEnabled = m_bScriptEnabled
    m_oWebView.IsStatusBarEnabled = m_bStatusBarEnabled
    If m_dblZoomFactor > 0 Then
        m_oWebView.ZoomFactor = m_dblZoomFactor
    End If
    m_oWebView.PreferredColorScheme = CLng(m_eColorScheme)
    If LenB(m_sUserAgent) <> 0 Then
        m_oWebView.UserAgent = m_sUserAgent
    End If
    m_oWebView.IsMuted = m_bIsMuted
    m_oWebView.IsZoomControlEnabled = m_bIsZoomControlEnabled
    m_oWebView.IsPinchZoomEnabled = m_bIsPinchZoomEnabled
    m_oWebView.IsSwipeNavigationEnabled = m_bIsSwipeNavEnabled
    m_oWebView.IsBuiltInErrorPageEnabled = m_bIsBuiltInErrorEnabled
    m_oWebView.AreBrowserAcceleratorKeysEnabled = m_bAreAccelKeysEnabled
    m_oWebView.IsPasswordAutosaveEnabled = m_bIsPasswordAutosave
    m_oWebView.IsGeneralAutofillEnabled = m_bIsGeneralAutofill
    m_oWebView.AreHostObjectsAllowed = m_bAreHostObjectsAllowed
    m_oWebView.IsWebMessageEnabled = m_bIsWebMessageEnabled
    m_oWebView.jsCallTimeOutSeconds = m_dblJsTimeoutSeconds
    If LenB(m_sDefaultDownloadFolder) <> 0 Then
        m_oWebView.DefaultDownloadFolderPath = m_sDefaultDownloadFolder
    End If
End Sub

Private Function pvIsUserMode() As Boolean
    On Error Resume Next
    pvIsUserMode = Ambient.UserMode
    If Err.Number <> 0 Then
        pvIsUserMode = True
    End If
End Function

Private Function pvEnsureInitialized() As Boolean
    If m_bInitialized Then
        pvEnsureInitialized = True
        Exit Function
    End If
    If pvIsUserMode() Then
        pvEnsureInitialized = Initialize()
    End If
End Function

Private Sub pvSyncCommandStates()
    Dim bBack       As Boolean
    Dim bForward    As Boolean

    If Not m_bInitialized Or m_oWebView Is Nothing Then
        Exit Sub
    End If
    On Error Resume Next
    bBack = m_oWebView.CanGoBack
    bForward = m_oWebView.CanGoForward
    On Error GoTo 0
    If bBack <> m_bLastCanGoBack Then
        m_bLastCanGoBack = bBack
        RaiseEvent CommandStateChange(CSC_NAVIGATEBACK, bBack)
    End If
    If bForward <> m_bLastCanGoForward Then
        m_bLastCanGoForward = bForward
        RaiseEvent CommandStateChange(CSC_NAVIGATEFORWARD, bForward)
    End If
End Sub

Private Function pvVariantToStream(vData As Variant, ByRef bHasData As Boolean) As IUnknown
    Dim baBytes()   As Byte
    Dim lLen        As Long

    On Error GoTo EH
    bHasData = False
    If IsEmpty(vData) Or IsNull(vData) Then
        Exit Function
    End If
    If IsObject(vData) Then
        If Not vData Is Nothing Then
            Set pvVariantToStream = vData
            bHasData = True
        End If
        Exit Function
    End If
    If VarType(vData) = (vbArray Or vbByte) Then
        baBytes = vData
    ElseIf IsArray(vData) Then
        Exit Function
    Else
        baBytes = StrConv(CStr(vData), vbFromUnicode)
    End If
    On Error Resume Next
    lLen = UBound(baBytes) - LBound(baBytes) + 1
    If Err.Number <> 0 Or lLen <= 0 Then
        Err.Clear
        Exit Function
    End If
    Err.Clear
    On Error GoTo EH
    Set pvVariantToStream = SHCreateMemStream(baBytes(LBound(baBytes)), lLen)
    bHasData = Not (pvVariantToStream Is Nothing)
    Exit Function
EH:
    m_sLastError = Err.Description
    bHasData = False
End Function

Private Function pvEscapeJsString(ByVal sText As String) As String
    Dim lIdx        As Long
    Dim lLen        As Long
    Dim sCh         As String
    Dim lCode       As Long
    Dim sParts()    As String

    lLen = Len(sText)
    If lLen = 0 Then
        pvEscapeJsString = """"""
        Exit Function
    End If
    ReDim sParts(0 To lLen + 1)
    sParts(0) = """"
    For lIdx = 1 To lLen
        sCh = Mid$(sText, lIdx, 1)
        lCode = AscW(sCh) And &HFFFF&
        Select Case lCode
        Case 92 ' backslash
            sParts(lIdx) = "\\"
        Case 34 ' double quote
            sParts(lIdx) = "\"""
        Case 39 ' single quote
            sParts(lIdx) = "\'"
        Case 13 ' CR
            sParts(lIdx) = "\r"
        Case 10 ' LF
            sParts(lIdx) = "\n"
        Case 9  ' TAB
            sParts(lIdx) = "\t"
        Case 60 ' <
            sParts(lIdx) = "\u003C"
        Case 62 ' >
            sParts(lIdx) = "\u003E"
        Case &H2028&
            sParts(lIdx) = "\u2028"
        Case &H2029&
            sParts(lIdx) = "\u2029"
        Case Is < 32
            sParts(lIdx) = "\u" & Right$("000" & Hex$(lCode), 4)
        Case Else
            sParts(lIdx) = sCh
        End Select
    Next
    sParts(lLen + 1) = """"
    pvEscapeJsString = Join(sParts, vbNullString)
End Function

Private Sub pvAssignVariant(vDest As Variant, vSrc As Variant)
    If IsObject(vSrc) Then
        Set vDest = vSrc
    Else
        vDest = vSrc
    End If
End Sub
